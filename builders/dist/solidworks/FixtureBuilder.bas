Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.3 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.3"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Documents\\FixtureBuilder (created if missing). No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
' Metres: how far from the plane a tangent component's box may start (outside) or end (inside).
Private Const SIDE_TOL As Double = 0.00005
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
Private Const swAddMateError_NoError As Long = 1
Private Const swFmFillet As Long = 1
Private Const swFmBaseFlange As Long = 34
Private Const swFmCornerRelief As Long = 120
Private Const swFeatureFilletType_VariableRadius As Long = 1
Private Const swCornerReliefBendType_TwoBend As Long = 0
Private Const swCornerCircularRelief As Long = 0
Private Const swCornerSquareRelief As Long = 1
Private Const swCornerTearRelief As Long = 3
Private Const swEndCondBlind As Long = 0
Private Const swChamferAngleDistance As Long = 1
Private Const swMateTANGENT As Long = 4
Private Const swMateAlignALIGNED As Long = 0
Private Const swMateAlignANTI_ALIGNED As Long = 1
Private Const swComponentHidden As Long = 0
Private Const swComponentVisible As Long = 1
Private Const swSpecifyDisplayState As Long = 3
Private Const swDocASSEMBLY As Long = 2
Private Const swOpenDocOptions_Silent As Long = 1
Private app As Object
Private doc As Object
Private refs As Object
Private lastFeature As Object
Private root As String
Private currentFolder As String
Private components As Object
Private stateChecks As Collection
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
Private lastDimension As Object
Private widthDimension As Object
Private drivenDimensions(15) As Object
Private drivenExpected(15) As Double
Private drivenLabels(15) As String
Private drivenCount As Long
Private flangeEdges(7) As Object
Private flangeSketches(7) As Object

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
102     On Error GoTo Fatal
103     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
105     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
107     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
108     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
110     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
112     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
113     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
115     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
117     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
118     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
120     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
122     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
123     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
125     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
127     revision = app.RevisionNumber()
128     pieces = Split(revision, ".")
129     swMajor = CLng(pieces(0))
130     version = CStr(CLng(pieces(0)) + 1992)
131     build = "0"
132     If UBound(pieces) > 0 Then
133         build = pieces(1)
134         For i = 2 To UBound(pieces)
135             build = build & "-" & pieces(i)
        Next i
    End If
138     target = OUTPUT_FOLDER
139     Set fs = CreateObject("Scripting.FileSystemObject")
140     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
143         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
145         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
147     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
149     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
152     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
154     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
156     oldStep = app.GetUserPreferenceIntegerValue(78)
157     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
159     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
160     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
162     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
163     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision
164     For i = 0 To 99 - 1
165         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
167     Set shellApp = CreateObject("WScript.Shell")
168     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
172     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
173     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
174     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
177     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
178     On Error Resume Next
179     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
180     Resume Cleanup
Cleanup:
182     On Error Resume Next
183     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
185     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
186     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
187     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
189     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
190     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
191     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
193     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
194     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
195     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
197     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
198     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
199     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
201     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
202     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
203     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
213     On Error GoTo Failed
214     Set doc = Nothing
215     Set loadedDocs = Nothing
216     started = Timer
217     identity = DesignId(index)
218     currentIdentity = identity
219     Set mitigations = CreateObject("Scripting.Dictionary")
220     Set primaryFailures = CreateObject("Scripting.Dictionary")
221     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
222     matrixLogged = False
223     drivenCount = 0
224     Set widthDimension = Nothing
225     apiInputs = "": callInputs = ""
226     stepLabel = identity & ": preflight"
227     status = "failed"
228     files = "[]"
229     currentFolder = folder
230     message = Unsupported(index)
231     If Len(message) = 0 Then message = MissingDependency(index, folder)
232     If Len(message) = 0 Then message = VersionGate(index, major)
233     If major < 26 Then message = "needs SolidWorks 2018+"
234     If Len(message) > 0 Then
235         status = "not_scripted"
236         GoTo Finished
    End If
238     Set refs = CreateObject("Scripting.Dictionary")
239     Set components = CreateObject("Scripting.Dictionary")
240     Set stateChecks = New Collection
241     Set loadedDocs = New Collection
242     Set lastFeature = Nothing
243     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
245     Set doc = app.NewDocument(template, 0, 0#, 0#)
246     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
248     oldFeatureErrors = doc.ShowFeatureErrorDialog
249     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
251     doc.ShowFeatureErrorDialog = False
252     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
254     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
255     VerifyEquations
256     If Not IsAssembly(index) Then VerifyDesign index
257     Set fs = CreateObject("Scripting.FileSystemObject")
258     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
259     stepFile = identity & ".step"
260     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
262     SaveFile fs.BuildPath(folder, native)
263     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
265     SaveFile fs.BuildPath(folder, stepFile)
    stepLabel = currentIdentity & ": Count"
267     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
269         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
271         app.CloseDoc doc.GetTitle()
272         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
274         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
276     status = "ok"
277     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
278     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
281     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
282     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
283     status = "failed"
284     files = "[]"
285     Resume Finished
Finished:
287     On Error GoTo ReportFailed
288     priorRows = resultRows
289     If Len(priorRows) > 0 Then priorRows = priorRows & ","
290     GoSub PersistRow
291     On Error GoTo CleanupFailed
292     EndEntity
293     If status <> "ok" Then
294         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
296         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
298         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
300         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
302     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
304         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
306         app.CloseDoc doc.GetTitle()
    End If
308     Set doc = Nothing
309     If Not loadedDocs Is Nothing Then
310         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
312             app.CloseDoc CStr(title)
        Next title
    End If
315     Set loadedDocs = Nothing
316     On Error GoTo ReportFailed
317     GoSub PersistRow
318     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
319     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
322     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
323     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
324     status = "failed"
325     files = "[]"
326     GoSub PersistRow
327     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
330     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
332     elapsed = Timer - started
333     If elapsed < 0 Then elapsed = elapsed + 86400#
334     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
338     resultRows = priorRows & resultRow
339     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
340     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
346     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
347     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
352     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
354     TryTopologySelect = topology.Select4(appendSelection, data)
355     Exit Function
Failed:
357     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
362     If swMajor < 34 And Not always Then Exit Sub
363     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
364     mitigations(itemName) = mitigations(itemName) + 1
365     If primaryFailed Then
366         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
367         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
368         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
374     For Each itemName In mitigations.Keys
375         If Len(entries) > 0 Then entries = entries & " "
376         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
377         If primaryFailures.Exists(itemName) Then
378             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
381     If Len(entries) = 0 Then entries = "none"
382     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
387     For Each itemName In mitigations.Keys
388         If Len(entries) > 0 Then entries = entries & ","
389         counts = "{""count"":" & CStr(mitigations(itemName))
390         If primaryFailures.Exists(itemName) Then
391             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
393         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
395     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
400     channel = FreeFile
401     Open folder & "\FixtureBuilder.log" For Append As #channel
402     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
405     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
410     Set fs = CreateObject("Scripting.FileSystemObject")
411     If Len(tried) > 0 Then tried = tried & "; "
412     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
414     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
421     Set fs = CreateObject("Scripting.FileSystemObject")
422     Select Case kind
        Case "part"
424             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
426             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
428             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
430     If Len(override) > 0 Then
431         candidate = TryTemplate(override, tried)
432         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
435     defaultTemplate = app.GetUserPreferenceStringValue(preference)
436     If Len(defaultTemplate) > 0 Then
437         candidate = TryTemplate(defaultTemplate, tried)
438         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
441     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
443     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
445     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
447     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
449     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
451     extension = fs.GetExtensionName(filename)
452     For Each folder In Split(folders, ";")
453         folder = Trim$(CStr(folder))
454         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
456             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
457             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
459             match = fs.BuildPath(folder, "*." & extension)
460             If Len(tried) > 0 Then tried = tried & "; "
461             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
463             If fs.FolderExists(folder) Then
464                 match = Dir$(match)
465                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
467                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
468                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
469                     match = Dir$()
                Loop
            End If
        End If
    Next folder
474     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
478     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
484     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
485     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
491     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
493     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
495     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
497     Set manager = doc.Extension.CustomPropertyManager("")
498     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
500         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
502         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
505     configs = doc.GetConfigurationNames()
506     If Not IsEmpty(configs) Then
507         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
509             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
510             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
512                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
514                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
522     text = Replace(text, "\", "\\")
523     text = Replace(text, Chr$(34), "\" & Chr$(34))
524     text = Replace(text, vbCr, "\r")
525     text = Replace(text, vbLf, "\n")
526     text = Replace(text, vbTab, "\t")
527     For code = 0 To 31
528         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
530     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
535     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
536     Set regex = CreateObject("VBScript.RegExp")
537     regex.Global = True
538     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
539     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
544     Set stream = CreateObject("ADODB.Stream")
545     stream.Type = 2
546     stream.Charset = "utf-8"
547     stream.Open
548     stream.WriteText text
549     stream.Position = 0
550     stream.Type = 1
551     stream.Position = 3
552     Set binaryStream = CreateObject("ADODB.Stream")
553     binaryStream.Type = 1
554     binaryStream.Open
555     stream.CopyTo binaryStream
556     binaryStream.SaveToFile path, 2
557     binaryStream.Close
558     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
562     If itemName = "last" Then
563         Set Ref = lastFeature
    Else
565         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
570     Require feature, "Feature API returned no feature"
571     Set lastFeature = feature
572     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
574     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
578     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
582     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
588     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
590     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
592     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
594     If TypeOf entity Is SldWorks.SketchSegment Then
595         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
597         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
599         Set topology = entity
600         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
604             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
605             selected = TryTopologySelect(topology, appendSelection, data)
606             afterSelect = before
607             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
609                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
610                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
611                 If Select4Grew(appendSelection, before, afterSelect) Then
612                     RecordMitigation "select4-false-but-selected", True
613                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
614                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
619             selected = topology.Select4(appendSelection, data)
        End If
621         If Not selected Then
622             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
623             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
625             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
626                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
628             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
636     If appendSelection Then
637         Select4Grew = (after = before + 1)
    Else
639         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
648     If Not appendSelection Then Exit Function
649     RecordMitigation "multiselect2-append-count", True
650     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
651     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
652     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
653     If after <> before + 1 Then Exit Function
654     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
655     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
661     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
662     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
663     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
664     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
671     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
673     bodies = PartDocument(doc).GetBodies2(0, False)
674     If Not IsEmpty(bodies) Then
675         For Each body In bodies
676             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
678                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
681                 entities = body.GetEdges()
            End If
683             If Not IsEmpty(entities) Then
684                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
686                     closeFlag = entity.GetClosestPointOn(x, y, z)
687                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
688                     matches = False
689                     If distance <= 0.0000001 ^ 2 Then
690                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
692                             normal = entity.Normal
693                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
696                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
698                             tangent = curve.Evaluate2(closeFlag(3), 1)
699                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
700                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
703                     If matches Then
704                         count = count + 1
705                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
711     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
717     doc.ClearSelection2 True
718     If Not face Is Nothing Then
719         sketchPlane = "face"
720         Pick face, False, 0
    Else
722         sketchPlane = plane
723         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
725         Set feature = doc.FirstFeature()
726         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
728             If feature.GetTypeName2() = "RefPlane" Then
729                 If count = wanted Then Exit Do
730                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
733             Set feature = feature.GetNextFeature()
        Loop
735         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
737         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
738         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
740             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
741             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
743             doc.ClearSelection2 True
744             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
746             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
750     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
752     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
757     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
759     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
760     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
761     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
763     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
765     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
766     Require active, "Assembly activation failed"
767     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
769     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
770     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
772     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
773     Set components(itemName) = component
774     Ground component, grounded
775     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
780     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
782     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
783     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
785         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
788         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
794     Set assemblyDoc = doc
795     On Error GoTo Failed
796     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
798     Set doc = component.GetModelDoc2()
799     Require doc, "Component model is not loaded"
800     Set entity = Geom(kind, x, y, z, nx, ny, nz)
801     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
803     Set ComponentGeom = component.GetCorrespondingEntity(entity)
804     Require ComponentGeom, "Component entity mapping failed"
805     Exit Function
Failed:
807     message = "(line " & CStr(Erl) & "): " & Err.Description
808     Set doc = assemblyDoc
809     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
815     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
817     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
818     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
828     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
830     bodies = PartDocument(doc).GetBodies2(0, False)
831     If Not IsEmpty(bodies) Then
832         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
834             entities = body.GetFaces()
835             If Not IsEmpty(entities) Then
836                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
838                     closeFlag = entity.GetClosestPointOn(x, y, z)
839                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
841                         Set surface = entity.GetSurface()
842                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
844                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
846                                 params = surface.CylinderParams
847                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
848                                 If length > 0 Then
849                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
850                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
851                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
852                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
853                                     If size > 0.000000001 Then
854                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
855                                             count = count + 1
856                                             Set CylinderFace = entity
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next entity
            End If
        Next body
    End If
867     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
872     Set assemblyDoc = doc
873     On Error GoTo Failed
874     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
876     Set doc = component.GetModelDoc2()
877     Require doc, "Component model is not loaded"
878     Set entity = CylinderFace(x, y, z, nx, ny, nz)
879     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
881     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
882     Require ComponentCylinderGeom, "Component entity mapping failed"
883     Exit Function
Failed:
885     message = "(line " & CStr(Erl) & "): " & Err.Description
886     Set doc = assemblyDoc
887     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByRef sideOk As Boolean) As String
    ' Is the component (IComponent2.GetBox, assembly coordinates, metres) on the wanted side of the plane it touches?
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double
    stepLabel = currentIdentity & ": GetBox"
895     box = component.GetBox(False, False)
896     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
897     If nx <> 0 Then
898         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
900         index = 1: sign = ny: plane = py
    Else
902         index = 2: sign = nz: plane = pz
    End If
904     a = sign * (box(index) - plane)
905     b = sign * (box(index + 3) - plane)
906     low = a: high = b
907     If b < a Then
908         low = b: high = a
    End If
910     If wantOutside Then
911         sideOk = Abs(low) <= SIDE_TOL And high > SIDE_TOL
    Else
913         sideOk = Abs(high) <= SIDE_TOL And low < -SIDE_TOL
    End If
915     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane (wanted " & IIf(wantOutside, "outside: starting at 0 and rising", "inside: ending at 0 and falling") & ")"
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
920     For Each item In values
921         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
927     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
929     For Each key In components.Keys
930         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
932         map(CStr(key)) = CStr(component.Name2)
    Next key
934     Set ComponentInstances = map
End Function

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    stepLabel = currentIdentity & ": ConfigurationManager"
942     Set configManager = doc.ConfigurationManager
943     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
945     existing = doc.GetConfigurationNames()
946     If Not IsEmpty(existing) Then
947         For Each item In existing
948             If Len(names) > 0 Then names = names & ", "
949             names = names & CStr(item)
950             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
954     Set config = configManager.ActiveConfiguration
955     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
957     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
960     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
961     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
963     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
965     If config.Name <> configName Then
966         RecordMitigation "configuration-activate-after-add", True, True
    stepLabel = currentIdentity & ": ShowConfiguration2"
968         If Not doc.ShowConfiguration2(configName) Then Err.Raise 5, , "Cannot activate the new configuration " & configName & " (active: " & config.Name & ")"
969         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
971     For Each item In targets
972         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": ClearSelection2"
974         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": SetSuppression2"
976         If component.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2(0) did not return swSuppressionChangeOk (2) for " & CStr(item) & " in configuration " & configName
    Next item
978     wanted = master
979     If requestedActive <> "master" Then wanted = configName
    stepLabel = currentIdentity & ": ShowConfiguration2"
981     If Not doc.ShowConfiguration2(wanted) Then Err.Raise 5, , "Cannot activate configuration " & wanted & " (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
983     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
985     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
986     Set entry = CreateObject("Scripting.Dictionary")
987     entry("kind") = "configuration"
988     entry("master") = master
989     entry("name") = configName
990     entry("active") = wanted
991     entry("targets") = targets
992     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
994     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1002     Set configManager = doc.ConfigurationManager
1003     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1005     Set config = configManager.ActiveConfiguration
1006     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1008     states = config.GetDisplayStates()
1009     If Not IsEmpty(states) Then
1010         For Each item In states
1011             If Len(names) > 0 Then names = names & ", "
1012             names = names & CStr(item)
1013             defaultState = CStr(item)
1014             count = count + 1
        Next item
    End If
1017     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1018     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1020     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1022     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1023     For Each item In targets
1024         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1026         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1028         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1030             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1032             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1034             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1035             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1038     wanted = defaultState
1039     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1041     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1042     Set entry = CreateObject("Scripting.Dictionary")
1043     entry("kind") = "display_state"
1044     entry("default") = defaultState
1045     entry("name") = stateName
1046     entry("active") = wanted
1047     entry("targets") = targets
1048     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1050     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1055     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1057     everyComponent = AssemblyDocument(model).GetComponents(True)
1058     If Not IsEmpty(everyComponent) Then
1059         For Each item In everyComponent
1060             Set component = item
    stepLabel = currentIdentity & ": Name2"
1062             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1065     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1073     existing = model.GetConfigurationNames()
1074     For Each item In existing
1075         If Len(names) > 0 Then names = names & ", "
1076         names = names & CStr(item)
1077         count = count + 1
1078         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1080     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1082     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1084     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1086     active = config.Name
1087     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1088     Set instanceMap = entry("components")
1089     For Each item In existing
    stepLabel = currentIdentity & ": ShowConfiguration2"
1091         If Not model.ShowConfiguration2(CStr(item)) Then Err.Raise 5, , "Cannot activate saved configuration " & CStr(item)
1092         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1094         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1096             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1097             Set component = parts(CStr(instanceMap(label)))
1098             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1100             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
    stepLabel = currentIdentity & ": ShowConfiguration2"
1104     If Not model.ShowConfiguration2(active) Then Err.Raise 5, , "Cannot reactivate saved configuration " & active
1105     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1110     Set parts = SavedComponents(model)
1111     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1113     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1115         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1116         Set component = parts(CStr(instanceMap(label)))
1117         expected = swComponentVisible
1118         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1120         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1128     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1130     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1132     states = config.GetDisplayStates()
1133     For Each item In states
1134         If Len(names) > 0 Then names = names & ", "
1135         names = names & CStr(item)
1136         count = count + 1
1137         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1139     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1141     CheckVisibility model, entry, CStr(entry("active"))
1142     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1144         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1145         CheckVisibility model, entry, CStr(item)
    Next item
1147     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1154     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1155     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1156     Require model, "The saved assembly could not be reopened to read its states back"
1157     On Error GoTo Failed
1158     For Each entry In stateChecks
1159         If Len(report) > 0 Then report = report & "; "
1160         If CStr(entry("kind")) = "configuration" Then
1161             report = report & ReadBackConfiguration(model, entry)
        Else
1163             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1167     app.CloseDoc model.GetTitle()
1168     CheckSavedStates = "saved file read back: " & report
1169     Exit Function
Failed:
1171     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1173     app.CloseDoc model.GetTitle()
1174     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1179     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1181     Set feature = doc.FirstFeature()
1182     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1184         If feature.GetTypeName2() = "RefPlane" Then
1185             If count = wanted Then Exit Do
1186             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1189         Set feature = feature.GetNextFeature()
    Loop
1191     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1195     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1196     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1198         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1199         Require feature, "Reference plane failed"
1200         Set feature = NewestFeature()
    End If
1202     Require feature, "Reference plane failed"
1203     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1209     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1211     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1213     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1214     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1216     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1218     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1220     doc.ClearSelection2 True
1221     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1223     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1224     Set WorldAxis = NewestFeature()
1225     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1231     Set vertex = edge.GetStartVertex()
1232     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1234     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1236     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1237     For i = 0 To 1
1238         Set vertex = vertices(i)
1239         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1241         point = vertex.GetPoint()
1242         If PointDistance(point, startPoint) <= 0.0000001 Then
1243             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1245             radii(i) = endRadius
        Else
1247             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1250     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1251     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1255     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1261     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1262     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1264     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1269     ReDim result(LBound(values) To UBound(values))
1270     For i = LBound(values) To UBound(values)
1271         result(i) = CDbl(values(i))
    Next i
1273     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1278     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1280     Set point = app.GetMathUtility().CreatePoint(coordinates)
1281     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1283     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1285     Set point = point.MultiplyTransform(sketchTransform)
1286     Require point, "Math point transform failed"
1287     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1290         values = point.ArrayData
1291         RecordMitigation "arraydata-copy-always"
1292         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1293             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1295             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1299         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1310     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1311     matrix = TransformValues(sketchTransform)
1312     If Not MatrixUsable(matrix) Then Exit Function
1313     localValues = MatrixPoint(matrix, x, y, z)
1314     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1315     RecordMitigation "localpoint-arraydata-mismatch"
1316     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1319     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1328     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1329     If planar Then
1330         mapped = PlaneMap(x, y, z)
1331         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1332             RecoverLocalPoint = mapped
1333             Exit Function
        End If
    End If
1336     RecordMitigation "localpoint-zero-detected"
1337     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1338     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1339     If Not matrixLogged Then
1340         If IsArray(matrix) Then
1341             note = note & " matrix=" & NumberList(matrix)
        Else
1343             note = note & " matrix=unavailable"
        End If
1345         matrixLogged = True
    End If
1347     If MatrixUsable(matrix) Then
1348         localValues = MatrixPoint(matrix, x, y, z)
1349         If planar Then
1350             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1351                 RecordMitigation "localpoint-matrix-mismatch"
1352                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1353                 localValues = Empty
            End If
        End If
1356         If IsArray(localValues) Then
1357             RecordMitigation "localpoint-matrix"
1358             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1359             RecoverLocalPoint = localValues
1360             Exit Function
        End If
    End If
1363     If planar Then
1364         RecordMitigation "localpoint-planemap"
1365         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1366         RecoverLocalPoint = mapped
1367         Exit Function
    End If
1369     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1370     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1376     On Error GoTo Failed
1377     TransformValues = sketchTransform.ArrayData
1378     Exit Function
Failed:
1380     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1386     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1396     If Not IsArray(matrix) Then Exit Function
1397     first = LBound(matrix)
1398     If UBound(matrix) - first < 12 Then Exit Function
1399     For i = 0 To 12
1400         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1402     For i = 0 To 2
1403         For j = 0 To 2
1404             dot = 0#
1405             For k = 0 To 2
1406                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1408             expected = 0#
1409             If i = j Then expected = 1#
1410             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1413     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1419     first = LBound(matrix)
1420     scaleFactor = CDbl(matrix(first + 12))
1421     For j = 0 To 2
1422         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1424     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1429     For i = LBound(values) To UBound(values)
1430         If i > LBound(values) Then text = text & ","
1431         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1433     NumberList = text
End Function

Private Sub BeginEntity()
1437     If swMajor < 34 Then Exit Sub
1438     oldAddToDB = doc.SketchManager.AddToDB
1439     entityModeSaved = True
1440     doc.SketchManager.AddToDB = True
1441     RecordMitigation "addtodb-always"
1442     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1446     If Not entityModeSaved Then Exit Sub
1447     doc.SketchManager.AddToDB = oldAddToDB
1448     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1456     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1458     Set display = doc.AddDimension2(x, y, z)
1459     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1461     Set value = display.GetDimension2(0)
1462     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1464     value.SystemValue = size
1465     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1472     Set equations = doc.GetEquationMgr()
1473     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1475     index = equations.Add2(equations.GetCount(), text, True)
1476     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1482     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1484     text = """" & target.FullName & """ = " & rightSide
1485     AddEquation text
1486     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1487     Set drivenDimensions(drivenCount) = target
1488     drivenExpected(drivenCount) = expected
1489     drivenLabels(drivenCount) = label & ": " & text
1490     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1495     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1497         measured = drivenDimensions(i).SystemValue
1498         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1506     Set feature = doc.FeatureByPositionReverse(0)
1507     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1509         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1511     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1517     Set feature = doc.FirstFeature()
1518     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1520         If feature.GetTypeName2() = wanted Then
1521             Set FindFeature = feature
1522             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1525         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1531     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1532     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1538     bodies = SolidBodies()
1539     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1541         properties = body.GetMassProperties(1#)
1542         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1544     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1551     direction(axisIndex) = side
1552     bodies = SolidBodies()
1553     first = True
1554     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1556         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1557         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1562         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1563         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1569     measured = MeasuredVolume()
1570     tolerance = 0.0001 * Abs(expected)
1571     If tolerance < 0.05 Then tolerance = 0.05
1572     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1573     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1578     measured = MeasuredExtreme(axisIndex, side)
1579     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1580     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1581     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1586     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1587     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1588     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1593     Set feature = FindFeature("SheetMetal")
1594     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1596     Set sheetData = feature.GetDefinition()
1597     Require sheetData, "Sheet-Metal feature data unavailable"
1598     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1603             Set allowance = sheetData.GetCustomBendAllowance()
1604             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1606             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1608             measured = allowance.KFactor
    End Select
1610     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1611     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1615     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1616     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1622     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1624         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1625         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1627         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1629         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1632     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1634     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1635     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1645     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1646     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1647     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1649     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1650     If Not feature Is Nothing Then
1651         Set BaseFlangeFeature = feature
1652         Exit Function
    End If
1654     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1658     RecordMitigation "baseflange-doc-example", True, True
1659     PrepareBaseFlange profileFeature, kFactor, False
1660     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1662     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1663     If Not feature Is Nothing Then
1664         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1666         Set sheet = FindFeature("SheetMetal")
1667         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1669         Set sheetData = sheet.GetDefinition()
1670         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1672         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
1674         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1676         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
1678         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1680         sheetData.ReleaseSelectionAccess
1681         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
1682         Set BaseFlangeFeature = feature
1683         Exit Function
    End If
1685     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
1687     RecordMitigation "baseflange-featuredata", True, True
1688     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1689     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1691     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
1692     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
1694     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
1696     baseData.Thickness = thickness
    stepLabel = currentIdentity & ": ReverseThickness"
1698     baseData.ReverseThickness = reverseSide
    stepLabel = currentIdentity & ": BendRadius"
1700     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
1702     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1704     Set feature = doc.FeatureManager.CreateFeature(baseData)
1705     If Not feature Is Nothing Then
1706         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
1707         Set BaseFlangeFeature = feature
1708         Exit Function
    End If
1710     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
1711     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the
    ' requested side of the sketch plane; ThickenDir's sense is not documented,
    ' so a wrong side is undone once and rebuilt with ThickenDir reversed.
    Dim profileFeature As Object, feature As Object, attempt As Long
    Dim reverseSide As Boolean, near As Double, far As Double, origin As Double, depth As Double, wrong As Boolean
1720     Set profileFeature = lastFeature
1721     Require profileFeature, "Base flange profileFeature sketch missing"
1722     origin = planeOffset * 1000#
1723     depth = thickness * 1000#
1724     For attempt = 0 To 1
1725         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, reverseSide)
1726         near = MeasuredExtreme(axisIndex, -side)
1727         far = MeasuredExtreme(axisIndex, side)
1728         If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then Exit For
1729         wrong = Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001
1730         If attempt = 1 Or Not wrong Then Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
1731         RecordMitigation "baseflange-thicken-reverse", True, True
    stepLabel = currentIdentity & ": EditUndo2"
1733         doc.EditUndo2 1
1734         If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
1735         reverseSide = True
    Next attempt
1737     If reverseSide Then fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
1738     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1739     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
1748     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1750     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1751     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1753     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1755     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1757     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1759     Set profileSketch = doc.SketchManager.ActiveSketch
1760     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1762     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1763     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1764     If IsArray(spanStart) Then
1765         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1766         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1767         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1771         doc.ClearSelection2 True
1772         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
1774         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
1776         segments = profileSketch.GetSketchSegments()
1777         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
1778         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
1780         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
1782         Set endPoint = profileLine.GetEndPoint2()
1783         Require startPoint, "Converted flange edge has no start point"
1784         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
1786         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
1788         pb = Array(endPoint.X, endPoint.Y, 0#)
1789         count = 4
    End If
1791     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
1792     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
1793     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
1794     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
1795     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
1796     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
1797     For i = 0 To count - 2
1798         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
1799         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1801         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
1802         EndEntity
1803         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
1806     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1808     doc.SketchManager.InsertSketch True
1809     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
1813     Set flangeEdges(0) = edge
1814     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
1815     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
1823     ReDim edges(count - 1)
1824     ReDim sketches(count - 1)
1825     For i = 0 To count - 1
1826         Set edges(i) = flangeEdges(i)
1827         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1830     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
1831     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
1832     edgeList = edges
1833     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
1835     result = flangeData.AddEdges(edgeList, sketchList)
1836     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
1838     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
1840     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
1842     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
1844     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
1846     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
1848     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
1850     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
1852     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
1854     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
1856     flangeData.UseDefaultBendRelief = (reliefMode = 0)
1857     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
1859         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
1861         flangeData.UseReliefRatio = (reliefMode = 1)
1862         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
1864             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
1867             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
1869             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
1873     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
1874     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1876     Set feature = doc.FeatureManager.CreateFeature(flangeData)
1877     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
1879     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
1880     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
1881         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
1883     Set EdgeFlange = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
1892     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
1894     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1896     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
1897     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
1899     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
1901     reliefError = cornerData.CollectAllCorners(reliefType, corners)
1902     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
1903     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
1904     For index = LBound(corners) To UBound(corners)
1905         Set cornerItem = corners(index)
1906         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
1908             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
1910             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
1912             cornerItem.SlotWidth = sizeValue
        End If
    Next index
1915     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
1917         reliefError = cornerData.GetCornerAtIndex(index, holder)
1918         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
1919         Set cornerItem = holder
1920         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
1922             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1926     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
1927     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
1928     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
1938     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
1940     b = edge.GetEndVertex().GetPoint()
1941     length = PointDistance(a, b)
1942     If kind = "width" Then
1943         If PointDistance(corner, b) < 0.000000001 Then
1944             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
1946             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
1948         startAt = firstValue: endAt = firstValue + secondValue
    Else
1950         k = 0
1951         For i = 1 To 2
1952             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
1954         If b(k) < a(k) Then
1955             swap = a: a = b: b = swap
        End If
1957         startAt = firstValue: endAt = length - secondValue
    End If
1959     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
1960     For i = 0 To 2
1961         unit(i) = (b(i) - a(i)) / length
1962         startPoint(i) = a(i) + unit(i) * startAt
1963         endPoint(i) = a(i) + unit(i) * endAt
    Next i
1965     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
1972     first = LBound(matrix)
1973     du = pb(0) - pa(0): dv = pb(1) - pa(1)
1974     length = Sqr(du * du + dv * dv)
1975     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
1976     nu = -dv / length: nv = du / length
1977     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
1978     If component * side < 0 Then
1979         nu = -nu: nv = -nv: component = -component
    End If
1981     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
1982     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean
1989     before = MeasuredExtreme(hemAxis, 1)
1990     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
1992         doc.ClearSelection2 True
1993         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
1994         callInputs = "Type=" & CStr(hemType) & " Position=Inside Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
1996         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
1997         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
1998         grew = MeasuredExtreme(hemAxis, 1) > before + 0.001
1999         If grew = (hemSide > 0) Then Exit For
2000         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & ")"
2001         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2003         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2005         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2007         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2008         reverseSide = True
    Next attempt
2010     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2012     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2013     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2018     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2019     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2020         RecordMitigation "hem-edge-at-flange-top", False, True
2021         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2027     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2028     Set BreakCornerFeature = NewestFeature()
2029     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2031     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2037     Set FoldedFlatPattern = FindFeature("FlatPattern")
2038     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2040     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2041     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2042     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
End Function

Private Function ChamferByReferenceFace(ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal edx As Double, ByVal edy As Double, ByVal edz As Double, ByVal fx As Double, ByVal fy As Double, ByVal fz As Double, ByVal fnx As Double, ByVal fny As Double, ByVal fnz As Double, ByVal distance As Double, ByVal angle As Double, ByVal wantFlipped As Boolean) As Object
    ' Round 5. Angle-distance chamfer whose first distance runs along the reference
    ' face (wantFlipped: along the other face). Which face the distance lands on is
    ' not stated in the InsertFeatureChamfer Help, so it is measured: the reference
    ' face's closest point to the old edge is distance away when the distance runs
    ' along it and distance*tan(angle) away otherwise. A wrong side is deleted and
    ' rebuilt with the Flip option toggled once; anything else fails.
    Dim feature As Object, face As Object, closeFlag As Variant, attempt As Long, flipBit As Boolean
    Dim along As Double, across As Double, wanted As Double, other As Double, measured As Double
2054     along = distance: across = distance * Tan(angle)
2055     If wantFlipped Then
2056         wanted = across: other = along
    Else
2058         wanted = along: other = across
    End If
2060     flipBit = wantFlipped
2061     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2063         doc.ClearSelection2 True
2064         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2065         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2067         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2068         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2069         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2071         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2072         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2073         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2074         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2075         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2077         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2079         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2081         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2082         flipBit = Not flipBit
    Next attempt
2084     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2085     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2092     RecordMitigation "fillet3-variable-doc-example", True, True
2093     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2095     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2097         doc.ClearSelection2 True
2098         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2101     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2102     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String
2113     RecordMitigation "fillet-variable-featuredata", True, True
2114     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
2115     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
2116     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
2118     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2120     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
2121     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
2123     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
2124     Set edgeArray(0) = edge
2125     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
2127     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2129     count = filletData.FilletItemsCount
2130     If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge; two end-vertex items expected (" & callInputs & ")"
    stepLabel = currentIdentity & ": GetStartVertex"
2132     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
2134     Set ends(1) = edge.GetEndVertex()
2135     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
2137         Set filletItem = filletData.GetFilletItemAtIndex(index)
2138         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
2139         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
2141         point = filletItem.GetPoint()
2142         failure = Err.Description
2143         If Err.Number <> 0 Then point = Empty
2144         Err.Clear
2145         On Error GoTo 0
2146         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
2147         matched = -1
2148         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
2150             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
2152         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
2153         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
2154         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
2156         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2159     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
2160     If VariableFilletFeatureData Is Nothing Then
2161         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
2163         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function DesignId(ByVal index As Long) As String
2168     Select Case index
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
2272     Select Case index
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
        Case 15: Unsupported = ""
        Case 16: Unsupported = ""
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
        Case 29: Unsupported = ""
        Case 30: Unsupported = ""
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
        Case 49: Unsupported = ""
        Case 50: Unsupported = ""
        Case 51: Unsupported = ""
        Case 52: Unsupported = ""
        Case 53: Unsupported = ""
        Case 54: Unsupported = ""
        Case 55: Unsupported = ""
        Case 56: Unsupported = ""
        Case 57: Unsupported = "sheetmetal hem double: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 58: Unsupported = "sheetmetal hem teardrop: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 59: Unsupported = "sheetmetal hem rolled: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 60: Unsupported = ""
        Case 61: Unsupported = ""
        Case 62: Unsupported = ""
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
        Case 87: Unsupported = ""
        Case 88: Unsupported = ""
        Case 89: Unsupported = ""
        Case 90: Unsupported = ""
        Case 91: Unsupported = ""
        Case 92: Unsupported = ""
        Case 93: Unsupported = ""
        Case 94: Unsupported = ""
        Case 95: Unsupported = ""
        Case 96: Unsupported = ""
        Case 97: Unsupported = ""
        Case 98: Unsupported = "drawing: the four linear dimensions (40, 30, 5, 25) are not implemented: each needs a drawing-view edge selected by its sheet position (the view transform of the model point) and its value read back, and the 25 only shows in the view looking down the hole; the sheet, views and DXF export would otherwise be CreateDrawViewFromModelView3, CreateUnfoldedViewAt3 and SaveAs with swDxfVersion"
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
2376     Select Case index
        Case 49: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 50: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 51: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 52: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 53: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 54: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 62: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
    End Select
End Function

Private Sub BuildDesign(ByVal index As Long)
2388     Select Case index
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
2492     checkFailures = ""
2493     checkReport = ""
2494     Select Case index
        Case 0
2496             ExpectVolume 6000.0#
2497             ExpectBound 0, -1, -10.0#
2498             ExpectBound 1, -1, -15.0#
2499             ExpectBound 2, -1, 0.0#
2500             ExpectBound 0, 1, 10.0#
2501             ExpectBound 1, 1, 15.0#
2502             ExpectBound 2, 1, 10.0#
        Case 1
2504             ExpectVolume 7200.0#
2505             ExpectBound 0, -1, -10.0#
2506             ExpectBound 1, -1, -15.0#
2507             ExpectBound 2, -1, 0.0#
2508             ExpectBound 0, 1, 10.0#
2509             ExpectBound 1, 1, 15.0#
2510             ExpectBound 2, 1, 12.0#
        Case 2
2512             ExpectVolume 62831.85#
2513             ExpectBound 0, -1, -30.0#
2514             ExpectBound 1, -1, -30.0#
2515             ExpectBound 2, -1, 0.0#
2516             ExpectBound 0, 1, 30.0#
2517             ExpectBound 1, 1, 30.0#
2518             ExpectBound 2, 1, 40.0#
        Case 3
2520             ExpectVolume 47123.89#
2521             ExpectBound 2, -1, 0.0#
2522             ExpectBound 2, 1, 40.0#
        Case 4
2524             ExpectVolume 5803.65#
2525             ExpectBound 0, -1, -10.0#
2526             ExpectBound 1, -1, -15.0#
2527             ExpectBound 2, -1, 0.0#
2528             ExpectBound 0, 1, 10.0#
2529             ExpectBound 1, 1, 15.0#
2530             ExpectBound 2, 1, 10.0#
        Case 5
2532             ExpectVolume 5671.7#
2533             ExpectBound 0, -1, -10.0#
2534             ExpectBound 1, -1, -15.0#
2535             ExpectBound 2, -1, 0.0#
2536             ExpectBound 0, 1, 10.0#
2537             ExpectBound 1, 1, 15.0#
2538             ExpectBound 2, 1, 10.0#
        Case 6
2540             ExpectVolume 5991.42#
2541             ExpectBound 0, -1, -10.0#
2542             ExpectBound 1, -1, -15.0#
2543             ExpectBound 2, -1, 0.0#
2544             ExpectBound 0, 1, 10.0#
2545             ExpectBound 1, 1, 15.0#
2546             ExpectBound 2, 1, 10.0#
        Case 7
2548             ExpectVolume 5980.69#
2549             ExpectBound 0, -1, -10.0#
2550             ExpectBound 1, -1, -15.0#
2551             ExpectBound 2, -1, 0.0#
2552             ExpectBound 0, 1, 10.0#
2553             ExpectBound 1, 1, 15.0#
2554             ExpectBound 2, 1, 10.0#
        Case 8
2556             ExpectVolume 5982.83#
2557             ExpectBound 0, -1, -10.0#
2558             ExpectBound 1, -1, -15.0#
2559             ExpectBound 2, -1, 0.0#
2560             ExpectBound 0, 1, 10.0#
2561             ExpectBound 1, 1, 15.0#
2562             ExpectBound 2, 1, 10.0#
        Case 9
2564             ExpectBound 0, -1, -10.0#
2565             ExpectBound 1, -1, -15.0#
2566             ExpectBound 2, -1, 0.0#
2567             ExpectBound 0, 1, 10.0#
2568             ExpectBound 1, 1, 15.0#
2569             ExpectBound 2, 1, 10.0#
        Case 10
2571             ExpectBound 0, -1, -10.0#
2572             ExpectBound 1, -1, -15.0#
2573             ExpectBound 2, -1, 0.0#
2574             ExpectBound 0, 1, 10.0#
2575             ExpectBound 1, 1, 15.0#
2576             ExpectBound 2, 1, 10.0#
        Case 11
2578             ExpectVolume 5990.0#
2579             ExpectBound 0, -1, -10.0#
2580             ExpectBound 1, -1, -15.0#
2581             ExpectBound 2, -1, 0.0#
2582             ExpectBound 0, 1, 10.0#
2583             ExpectBound 1, 1, 15.0#
2584             ExpectBound 2, 1, 10.0#
        Case 12
2586             ExpectVolume 5977.5#
2587             ExpectBound 0, -1, -10.0#
2588             ExpectBound 1, -1, -15.0#
2589             ExpectBound 2, -1, 0.0#
2590             ExpectBound 0, 1, 10.0#
2591             ExpectBound 1, 1, 15.0#
2592             ExpectBound 2, 1, 10.0#
        Case 13
2594             ExpectVolume 5980.0#
2595             ExpectBound 0, -1, -10.0#
2596             ExpectBound 1, -1, -15.0#
2597             ExpectBound 2, -1, 0.0#
2598             ExpectBound 0, 1, 10.0#
2599             ExpectBound 1, 1, 15.0#
2600             ExpectBound 2, 1, 10.0#
        Case 14
2602             ExpectVolume 5980.0#
2603             ExpectBound 0, -1, -10.0#
2604             ExpectBound 1, -1, -15.0#
2605             ExpectBound 2, -1, 0.0#
2606             ExpectBound 0, 1, 10.0#
2607             ExpectBound 1, 1, 15.0#
2608             ExpectBound 2, 1, 10.0#
        Case 15
2610             ExpectVolume 5976.91#
2611             ExpectBound 0, -1, -10.0#
2612             ExpectBound 1, -1, -15.0#
2613             ExpectBound 2, -1, 0.0#
2614             ExpectBound 0, 1, 10.0#
2615             ExpectBound 1, 1, 15.0#
2616             ExpectBound 2, 1, 10.0#
        Case 16
2618             ExpectVolume 5976.91#
2619             ExpectBound 0, -1, -10.0#
2620             ExpectBound 1, -1, -15.0#
2621             ExpectBound 2, -1, 0.0#
2622             ExpectBound 0, 1, 10.0#
2623             ExpectBound 1, 1, 15.0#
2624             ExpectBound 2, 1, 10.0#
        Case 17
2626             ExpectVolume 2098.5#
2627             ExpectBound 0, -1, -10.0#
2628             ExpectBound 1, -1, -15.0#
2629             ExpectBound 2, -1, 0.0#
2630             ExpectBound 0, 1, 10.0#
2631             ExpectBound 1, 1, 15.0#
2632             ExpectBound 2, 1, 10.0#
        Case 18
2634             ExpectVolume 2672.0#
2635             ExpectBound 0, -1, -10.0#
2636             ExpectBound 1, -1, -15.0#
2637             ExpectBound 2, -1, 0.0#
2638             ExpectBound 0, 1, 10.0#
2639             ExpectBound 1, 1, 15.0#
2640             ExpectBound 2, 1, 10.0#
        Case 19
2642             ExpectVolume 11623.01#
2643             ExpectBound 0, -1, 0.0#
2644             ExpectBound 1, -1, 0.0#
2645             ExpectBound 2, -1, 0.0#
2646             ExpectBound 0, 1, 60.0#
2647             ExpectBound 1, 1, 40.0#
2648             ExpectBound 2, 1, 5.0#
        Case 20
2650             ExpectVolume 11497.35#
2651             ExpectBound 0, -1, 0.0#
2652             ExpectBound 1, -1, 0.0#
2653             ExpectBound 2, -1, 0.0#
2654             ExpectBound 0, 1, 60.0#
2655             ExpectBound 1, 1, 40.0#
2656             ExpectBound 2, 1, 5.0#
        Case 21
2658             ExpectVolume 13288.94#
2659             ExpectBound 0, -1, -30.0#
2660             ExpectBound 1, -1, -30.0#
2661             ExpectBound 2, -1, 0.0#
2662             ExpectBound 0, 1, 30.0#
2663             ExpectBound 1, 1, 30.0#
2664             ExpectBound 2, 1, 5.0#
        Case 22
2666             ExpectVolume 13006.19#
2667             ExpectBound 0, -1, -30.0#
2668             ExpectBound 1, -1, -30.0#
2669             ExpectBound 2, -1, 0.0#
2670             ExpectBound 0, 1, 30.0#
2671             ExpectBound 1, 1, 30.0#
2672             ExpectBound 2, 1, 5.0#
        Case 23
2674             ExpectVolume 6250.0#
2675             ExpectBound 0, -1, -10.0#
2676             ExpectBound 1, -1, -20.0#
2677             ExpectBound 2, -1, 0.0#
2678             ExpectBound 0, 1, 10.0#
2679             ExpectBound 1, 1, 20.0#
2680             ExpectBound 2, 1, 10.0#
        Case 24
2682             ExpectVolume 6300.0#
2683             ExpectBound 0, -1, -10.0#
2684             ExpectBound 1, -1, -20.0#
2685             ExpectBound 2, -1, 0.0#
2686             ExpectBound 0, 1, 10.0#
2687             ExpectBound 1, 1, 20.0#
2688             ExpectBound 2, 1, 10.0#
        Case 25
2690             ExpectVolume 825.71#
        Case 26
2692             ExpectVolume 1290.17#
        Case 27
2694             ExpectBound 0, -1, -10.0#
2695             ExpectBound 1, -1, -10.0#
2696             ExpectBound 2, -1, 0.0#
2697             ExpectBound 0, 1, 10.0#
2698             ExpectBound 1, 1, 10.0#
2699             ExpectBound 2, 1, 30.0#
        Case 28
2701             ExpectBound 0, -1, -10.0#
2702             ExpectBound 1, -1, -10.0#
2703             ExpectBound 2, -1, 0.0#
2704             ExpectBound 0, 1, 10.0#
2705             ExpectBound 1, 1, 10.0#
2706             ExpectBound 2, 1, 40.0#
        Case 29
2708             ExpectVolume 6000.0#
2709             ExpectSize 0, 20.0#
2710             ExpectSize 1, 30.0#
2711             ExpectSize 2, 10.0#
        Case 30
2713             ExpectVolume 9375.0#
2714             ExpectSize 0, 25.0#
2715             ExpectSize 1, 30.0#
2716             ExpectSize 2, 12.5#
        Case 31
2718             ExpectVolume 392.7#
2719             ExpectBound 0, -1, -5.0#
2720             ExpectBound 1, -1, -5.0#
2721             ExpectBound 2, -1, 15.0#
2722             ExpectBound 0, 1, 5.0#
2723             ExpectBound 1, 1, 5.0#
2724             ExpectBound 2, 1, 20.0#
        Case 32
2726             ExpectVolume 392.7#
2727             ExpectBound 0, -1, -5.0#
2728             ExpectBound 1, -1, -5.0#
2729             ExpectBound 2, -1, 20.0#
2730             ExpectBound 0, 1, 5.0#
2731             ExpectBound 1, 1, 5.0#
2732             ExpectBound 2, 1, 25.0#
        Case 33
2734             ExpectVolume 299.43#
        Case 34
2736             ExpectVolume 318.09#
        Case 35
2738             ExpectVolume 6000.0#
2739             ExpectBound 0, -1, -10.0#
2740             ExpectBound 1, -1, -15.0#
2741             ExpectBound 2, -1, 0.0#
2742             ExpectBound 0, 1, 10.0#
2743             ExpectBound 1, 1, 15.0#
2744             ExpectBound 2, 1, 10.0#
        Case 36
2746             ExpectVolume 6000.0#
2747             ExpectBound 0, -1, -10.0#
2748             ExpectBound 1, -1, -15.0#
2749             ExpectBound 2, -1, 0.0#
2750             ExpectBound 0, 1, 10.0#
2751             ExpectBound 1, 1, 15.0#
2752             ExpectBound 2, 1, 10.0#
        Case 37
2754             ExpectVolume 392.7#
2755             ExpectSize 0, 5.0#
2756             ExpectSize 1, 5.0#
2757             ExpectSize 2, 20.0#
        Case 38
2759             ExpectVolume 12000.0#
2760             ExpectBound 0, -1, 0.0#
2761             ExpectBound 1, -1, 0.0#
2762             ExpectBound 2, -1, 0.0#
2763             ExpectBound 0, 1, 100.0#
2764             ExpectBound 1, 1, 60.0#
2765             ExpectBound 2, 1, 2.0#
2766             ExpectSheet "bend_radius", 1.0#
2767             ExpectSheet "k_factor", 0.44#
2768             ExpectSheet "thickness", 2.0#
        Case 39
2770             ExpectVolume 15000.0#
2771             ExpectBound 0, -1, 0.0#
2772             ExpectBound 1, -1, 0.0#
2773             ExpectBound 2, -1, 0.0#
2774             ExpectBound 0, 1, 100.0#
2775             ExpectBound 1, 1, 60.0#
2776             ExpectBound 2, 1, 2.5#
2777             ExpectSheet "bend_radius", 1.0#
2778             ExpectSheet "k_factor", 0.44#
2779             ExpectSheet "thickness", 2.5#
        Case 40
2781             ExpectVolume 15428.32#
2782             ExpectBound 0, -1, 0.0#
2783             ExpectBound 1, -1, 0.0#
2784             ExpectBound 2, -1, 0.0#
2785             ExpectBound 0, 1, 100.0#
2786             ExpectBound 2, 1, 20.0#
2787             ExpectSheet "bend_radius", 1.0#
2788             ExpectSheet "k_factor", 0.44#
2789             ExpectSheet "thickness", 2.0#
        Case 41
2791             ExpectVolume 16428.32#
2792             ExpectBound 0, -1, 0.0#
2793             ExpectBound 1, -1, 0.0#
2794             ExpectBound 2, -1, 0.0#
2795             ExpectBound 0, 1, 100.0#
2796             ExpectBound 2, 1, 25.0#
2797             ExpectSheet "bend_radius", 1.0#
2798             ExpectSheet "k_factor", 0.44#
2799             ExpectSheet "thickness", 2.0#
        Case 42
2801             ExpectSheet "bend_radius", 1.0#
2802             ExpectSheet "k_factor", 0.44#
2803             ExpectSheet "thickness", 2.0#
        Case 43
2805             ExpectSheet "bend_radius", 1.0#
2806             ExpectSheet "k_factor", 0.44#
2807             ExpectSheet "thickness", 2.0#
        Case 44
2809             ExpectSheet "bend_radius", 1.0#
2810             ExpectSheet "k_factor", 0.44#
2811             ExpectSheet "thickness", 2.0#
        Case 45
2813             ExpectBound 0, -1, 0.0#
2814             ExpectBound 1, -1, 0.0#
2815             ExpectBound 2, -1, 0.0#
2816             ExpectBound 0, 1, 100.0#
2817             ExpectBound 2, 1, 20.0#
2818             ExpectSheet "bend_radius", 1.0#
2819             ExpectSheet "k_factor", 0.44#
2820             ExpectSheet "thickness", 2.0#
        Case 46
2822             ExpectBound 0, -1, 0.0#
2823             ExpectBound 1, -1, 0.0#
2824             ExpectBound 2, -1, 0.0#
2825             ExpectBound 0, 1, 100.0#
2826             ExpectBound 2, 1, 20.0#
2827             ExpectSheet "bend_radius", 1.0#
2828             ExpectSheet "k_factor", 0.44#
2829             ExpectSheet "thickness", 2.0#
        Case 47
2831             ExpectVolume 15428.32#
2832             ExpectBound 0, -1, 0.0#
2833             ExpectBound 1, -1, 0.0#
2834             ExpectBound 2, -1, 0.0#
2835             ExpectBound 0, 1, 100.0#
2836             ExpectBound 2, 1, 20.0#
2837             ExpectSheet "bend_radius", 1.0#
2838             ExpectSheet "k_factor", 0.44#
2839             ExpectSheet "thickness", 2.0#
        Case 49
2841             ExpectBound 0, -1, 0.0#
2842             ExpectBound 1, -1, 0.0#
2843             ExpectBound 2, -1, 0.0#
2844             ExpectBound 2, 1, 20.0#
2845             ExpectSheet "bend_radius", 1.0#
2846             ExpectSheet "k_factor", 0.44#
2847             ExpectSheet "thickness", 2.0#
        Case 50
2849             ExpectBound 0, -1, 0.0#
2850             ExpectBound 1, -1, 0.0#
2851             ExpectBound 2, -1, 0.0#
2852             ExpectBound 2, 1, 20.0#
2853             ExpectSheet "bend_radius", 1.0#
2854             ExpectSheet "k_factor", 0.44#
2855             ExpectSheet "thickness", 2.0#
        Case 51
2857             ExpectBound 0, -1, 0.0#
2858             ExpectBound 1, -1, 0.0#
2859             ExpectBound 2, -1, 0.0#
2860             ExpectBound 2, 1, 20.0#
2861             ExpectSheet "bend_radius", 1.0#
2862             ExpectSheet "k_factor", 0.44#
2863             ExpectSheet "thickness", 2.0#
        Case 52
2865             ExpectBound 0, -1, 0.0#
2866             ExpectBound 1, -1, 0.0#
2867             ExpectBound 2, -1, 0.0#
2868             ExpectBound 2, 1, 20.0#
2869             ExpectSheet "bend_radius", 1.0#
2870             ExpectSheet "k_factor", 0.44#
2871             ExpectSheet "thickness", 2.0#
        Case 53
2873             ExpectBound 0, -1, 0.0#
2874             ExpectBound 1, -1, 0.0#
2875             ExpectBound 2, -1, 0.0#
2876             ExpectBound 2, 1, 20.0#
2877             ExpectSheet "bend_radius", 1.0#
2878             ExpectSheet "k_factor", 0.44#
2879             ExpectSheet "thickness", 2.0#
        Case 54
2881             ExpectBound 0, -1, 0.0#
2882             ExpectBound 1, -1, 0.0#
2883             ExpectBound 2, -1, 0.0#
2884             ExpectBound 2, 1, 20.0#
2885             ExpectSheet "bend_radius", 1.0#
2886             ExpectSheet "k_factor", 0.44#
2887             ExpectSheet "thickness", 2.0#
        Case 55
2889             ExpectVolume 16970.8#
2890             ExpectSheet "bend_radius", 1.0#
2891             ExpectSheet "k_factor", 0.44#
2892             ExpectSheet "thickness", 2.0#
        Case 56
2894             ExpectVolume 17027.88#
2895             ExpectSheet "bend_radius", 1.0#
2896             ExpectSheet "k_factor", 0.44#
2897             ExpectSheet "thickness", 2.0#
        Case 60
2899             ExpectVolume 16970.8#
2900             ExpectSheet "bend_radius", 1.0#
2901             ExpectSheet "k_factor", 0.44#
2902             ExpectSheet "thickness", 2.0#
        Case 61
2904             ExpectSheet "bend_radius", 1.0#
2905             ExpectSheet "k_factor", 0.44#
2906             ExpectSheet "thickness", 2.0#
        Case 62
2908             ExpectBound 0, -1, 0.0#
2909             ExpectBound 1, -1, 0.0#
2910             ExpectBound 2, -1, 0.0#
2911             ExpectBound 2, 1, 20.0#
2912             ExpectSheet "bend_radius", 1.0#
2913             ExpectSheet "k_factor", 0.44#
2914             ExpectSheet "thickness", 2.0#
        Case 63
2916             ExpectVolume 15428.32#
2917             ExpectSheet "bend_radius", 1.0#
2918             ExpectSheet "k_factor", 0.44#
2919             ExpectSheet "thickness", 2.0#
        Case 64
2921             ExpectVolume 15428.32#
2922             ExpectSheet "bend_radius", 1.0#
2923             ExpectSheet "k_factor", 0.44#
2924             ExpectSheet "thickness", 2.0#
        Case 65
2926             ExpectVolume 15428.32#
2927             ExpectSheet "bend_radius", 1.0#
2928             ExpectSheet "k_factor", 0.44#
2929             ExpectSheet "thickness", 2.0#
        Case 66
2931             ExpectVolume 15428.32#
2932             ExpectSheet "bend_radius", 1.0#
2933             ExpectSheet "k_factor", 0.44#
2934             ExpectSheet "thickness", 2.0#
        Case 67
2936             ExpectVolume 11996.14#
2937             ExpectBound 0, -1, 0.0#
2938             ExpectBound 1, -1, 0.0#
2939             ExpectBound 2, -1, 0.0#
2940             ExpectBound 0, 1, 100.0#
2941             ExpectBound 1, 1, 60.0#
2942             ExpectBound 2, 1, 2.0#
2943             ExpectSheet "bend_radius", 1.0#
2944             ExpectSheet "k_factor", 0.44#
2945             ExpectSheet "thickness", 2.0#
        Case 68
2947             ExpectVolume 11989.27#
2948             ExpectBound 0, -1, 0.0#
2949             ExpectBound 1, -1, 0.0#
2950             ExpectBound 2, -1, 0.0#
2951             ExpectBound 0, 1, 100.0#
2952             ExpectBound 1, 1, 60.0#
2953             ExpectBound 2, 1, 2.0#
2954             ExpectSheet "bend_radius", 1.0#
2955             ExpectSheet "k_factor", 0.44#
2956             ExpectSheet "thickness", 2.0#
        Case 69
2958             ExpectVolume 11984.55#
2959             ExpectBound 0, -1, 0.0#
2960             ExpectBound 1, -1, 0.0#
2961             ExpectBound 2, -1, 0.0#
2962             ExpectBound 0, 1, 100.0#
2963             ExpectBound 1, 1, 60.0#
2964             ExpectBound 2, 1, 2.0#
2965             ExpectSheet "bend_radius", 1.0#
2966             ExpectSheet "k_factor", 0.44#
2967             ExpectSheet "thickness", 2.0#
        Case 70
2969             ExpectVolume 11943.45#
2970             ExpectBound 0, -1, 0.0#
2971             ExpectBound 1, -1, 0.0#
2972             ExpectBound 2, -1, 0.0#
2973             ExpectBound 0, 1, 100.0#
2974             ExpectBound 1, 1, 60.0#
2975             ExpectBound 2, 1, 2.0#
2976             ExpectSheet "bend_radius", 1.0#
2977             ExpectSheet "k_factor", 0.44#
2978             ExpectSheet "thickness", 2.0#
        Case 71
2980             ExpectVolume 11830.35#
2981             ExpectBound 0, -1, 0.0#
2982             ExpectBound 1, -1, 0.0#
2983             ExpectBound 2, -1, 0.0#
2984             ExpectBound 0, 1, 100.0#
2985             ExpectBound 1, 1, 60.0#
2986             ExpectBound 2, 1, 2.0#
2987             ExpectSheet "bend_radius", 1.0#
2988             ExpectSheet "k_factor", 0.44#
2989             ExpectSheet "thickness", 2.0#
        Case 72
2991             ExpectVolume 11660.71#
2992             ExpectBound 0, -1, 0.0#
2993             ExpectBound 1, -1, 0.0#
2994             ExpectBound 2, -1, 0.0#
2995             ExpectBound 0, 1, 100.0#
2996             ExpectBound 1, 1, 60.0#
2997             ExpectBound 2, 1, 2.0#
2998             ExpectSheet "bend_radius", 1.0#
2999             ExpectSheet "k_factor", 0.44#
3000             ExpectSheet "thickness", 2.0#
        Case 73
3002             ExpectVolume 11660.71#
3003             ExpectBound 0, -1, 0.0#
3004             ExpectBound 1, -1, 0.0#
3005             ExpectBound 2, -1, 0.0#
3006             ExpectBound 0, 1, 100.0#
3007             ExpectBound 1, 1, 60.0#
3008             ExpectBound 2, 1, 2.0#
3009             ExpectSheet "bend_radius", 1.0#
3010             ExpectSheet "k_factor", 0.44#
3011             ExpectSheet "thickness", 2.0#
        Case 97
3013             ExpectVolume 9608.63#
3014             ExpectBound 0, -1, 0.0#
3015             ExpectBound 1, -1, 0.0#
3016             ExpectBound 2, -1, 0.0#
3017             ExpectBound 0, 1, 40.0#
3018             ExpectBound 1, 1, 30.0#
3019             ExpectBound 2, 1, 30.0#
    End Select
3021     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
3025     Select Case index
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
3129     Select Case index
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
3205             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3206             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
3208             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3209             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
3211             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3212             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
3214             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3215             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
3217             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3218             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
3220             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3221             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
3223             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3224             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
3226             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3227             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
3229             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3230             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
3232             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3233             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
3235             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3236             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
3238             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
3239             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
3241             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
3242             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
3244             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3245             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
3247             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3248             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
3250             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3251             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
3253             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3254             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
3256             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3257             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
3259             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3260             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
3262             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3263             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
3265             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3266             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
3268             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3269             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
3271             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3272             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3283     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3286     doc.ClearSelection2 True
3287     StartSketch "XY", Nothing, 0.0#
3288     p = LocalPoint(0.0#, 0.0#, 0.0#)
3289     q = p
3290     p(0) = p(0) - 0.01#
3291     p(1) = p(1) - 0.015#
3292     q(0) = q(0) + 0.01#
3293     q(1) = q(1) + 0.015#
3294     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3295     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3297     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3298     EndEntity
3299     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3300     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3301     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3303     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3305     doc.SketchManager.InsertSketch True
3306     Set feature = NewestFeature()
3307     Remember "0", feature
3308     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3311     doc.ClearSelection2 True
3312     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3314     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3316     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3317     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3325     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3328     doc.ClearSelection2 True
3329     StartSketch "XY", Nothing, 0.0#
3330     p = LocalPoint(0.0#, 0.0#, 0.0#)
3331     q = p
3332     p(0) = p(0) - 0.01#
3333     p(1) = p(1) - 0.015#
3334     q(0) = q(0) + 0.01#
3335     q(1) = q(1) + 0.015#
3336     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3337     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3339     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3340     EndEntity
3341     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3342     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3343     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3345     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3347     doc.SketchManager.InsertSketch True
3348     Set feature = NewestFeature()
3349     Remember "0", feature
3350     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3353     doc.ClearSelection2 True
3354     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3356     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3358     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3359     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
3368     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
3369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3371     doc.ClearSelection2 True
3372     StartSketch "XZ", Nothing, 0.0#
3373     p = LocalPoint(0.02#, 0.0#, 0.0#)
3374     q = LocalPoint(0.03#, 0.0#, 0.04#)
3375     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3376     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3378     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3379     EndEntity
3380     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3381     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3382     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3384     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3386     doc.SketchManager.InsertSketch True
3387     Set feature = NewestFeature()
3388     Remember "0", feature
3389     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
3390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3392     doc.ClearSelection2 True
3393     Set feature = Ref("last")
3394     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
3396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3398     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3400     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
3402     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
3403     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
3412     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
3413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3415     doc.ClearSelection2 True
3416     StartSketch "XZ", Nothing, 0.0#
3417     p = LocalPoint(0.02#, 0.0#, 0.0#)
3418     q = LocalPoint(0.03#, 0.0#, 0.04#)
3419     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3420     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3422     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3423     EndEntity
3424     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3425     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3426     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3430     doc.SketchManager.InsertSketch True
3431     Set feature = NewestFeature()
3432     Remember "0", feature
3433     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
3434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3436     doc.ClearSelection2 True
3437     Set feature = Ref("last")
3438     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
3440     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3442     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3444     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
3446     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
3447     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3456     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3459     doc.ClearSelection2 True
3460     StartSketch "XY", Nothing, 0.0#
3461     p = LocalPoint(0.0#, 0.0#, 0.0#)
3462     q = p
3463     p(0) = p(0) - 0.01#
3464     p(1) = p(1) - 0.015#
3465     q(0) = q(0) + 0.01#
3466     q(1) = q(1) + 0.015#
3467     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3468     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3470     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3471     EndEntity
3472     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3473     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3474     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3476     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3478     doc.SketchManager.InsertSketch True
3479     Set feature = NewestFeature()
3480     Remember "0", feature
3481     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3482     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3484     doc.ClearSelection2 True
3485     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3487     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3489     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3490     Remember "1", feature
3491     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3494     doc.ClearSelection2 True
3495     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
3496     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3498     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3499     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3508     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3511     doc.ClearSelection2 True
3512     StartSketch "XY", Nothing, 0.0#
3513     p = LocalPoint(0.0#, 0.0#, 0.0#)
3514     q = p
3515     p(0) = p(0) - 0.01#
3516     p(1) = p(1) - 0.015#
3517     q(0) = q(0) + 0.01#
3518     q(1) = q(1) + 0.015#
3519     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3520     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3522     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3523     EndEntity
3524     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3525     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3526     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3530     doc.SketchManager.InsertSketch True
3531     Set feature = NewestFeature()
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
3543     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3546     doc.ClearSelection2 True
3547     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
3548     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3550     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
3551     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3559     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3562     doc.ClearSelection2 True
3563     StartSketch "XY", Nothing, 0.0#
3564     p = LocalPoint(0.0#, 0.0#, 0.0#)
3565     q = p
3566     p(0) = p(0) - 0.01#
3567     p(1) = p(1) - 0.015#
3568     q(0) = q(0) + 0.01#
3569     q(1) = q(1) + 0.015#
3570     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3571     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3573     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3574     EndEntity
3575     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3576     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3577     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3579     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3581     doc.SketchManager.InsertSketch True
3582     Set feature = NewestFeature()
3583     Remember "0", feature
3584     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3587     doc.ClearSelection2 True
3588     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3590     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3592     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3593     Remember "1", feature
3594     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
3595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3597     doc.ClearSelection2 True
3598     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3600     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3601     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3602     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3610     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3613     doc.ClearSelection2 True
3614     StartSketch "XY", Nothing, 0.0#
3615     p = LocalPoint(0.0#, 0.0#, 0.0#)
3616     q = p
3617     p(0) = p(0) - 0.01#
3618     p(1) = p(1) - 0.015#
3619     q(0) = q(0) + 0.01#
3620     q(1) = q(1) + 0.015#
3621     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3622     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3624     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3625     EndEntity
3626     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3627     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3628     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3630     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3632     doc.SketchManager.InsertSketch True
3633     Set feature = NewestFeature()
3634     Remember "0", feature
3635     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3638     doc.ClearSelection2 True
3639     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3641     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3643     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3644     Remember "1", feature
3645     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
3646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3648     doc.ClearSelection2 True
3649     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3651     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3652     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3653     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3661     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3664     doc.ClearSelection2 True
3665     StartSketch "XY", Nothing, 0.0#
3666     p = LocalPoint(0.0#, 0.0#, 0.0#)
3667     q = p
3668     p(0) = p(0) - 0.01#
3669     p(1) = p(1) - 0.015#
3670     q(0) = q(0) + 0.01#
3671     q(1) = q(1) + 0.015#
3672     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3673     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3675     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3676     EndEntity
3677     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3678     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3679     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3681     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3683     doc.SketchManager.InsertSketch True
3684     Set feature = NewestFeature()
3685     Remember "0", feature
3686     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3689     doc.ClearSelection2 True
3690     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3692     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3694     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3695     Remember "1", feature
3696     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
3697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3699     doc.ClearSelection2 True
3700     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
3701     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3703     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3704     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3705     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
3715     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3718     doc.ClearSelection2 True
3719     StartSketch "XY", Nothing, 0.0#
3720     p = LocalPoint(0.0#, 0.0#, 0.0#)
3721     q = p
3722     p(0) = p(0) - 0.01#
3723     p(1) = p(1) - 0.015#
3724     q(0) = q(0) + 0.01#
3725     q(1) = q(1) + 0.015#
3726     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3727     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3729     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3730     EndEntity
3731     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3732     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3733     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3737     doc.SketchManager.InsertSketch True
3738     Set feature = NewestFeature()
3739     Remember "0", feature
3740     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3743     doc.ClearSelection2 True
3744     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3746     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3748     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3749     Remember "1", feature
3750     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
3751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3753     doc.ClearSelection2 True
3754     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
3755     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
3756     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3758     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
3759     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
3760     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
3761     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
3762     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
3772     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3775     doc.ClearSelection2 True
3776     StartSketch "XY", Nothing, 0.0#
3777     p = LocalPoint(0.0#, 0.0#, 0.0#)
3778     q = p
3779     p(0) = p(0) - 0.01#
3780     p(1) = p(1) - 0.015#
3781     q(0) = q(0) + 0.01#
3782     q(1) = q(1) + 0.015#
3783     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3784     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3786     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3787     EndEntity
3788     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3789     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3790     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3792     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3794     doc.SketchManager.InsertSketch True
3795     Set feature = NewestFeature()
3796     Remember "0", feature
3797     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3800     doc.ClearSelection2 True
3801     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3803     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3805     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3806     Remember "1", feature
3807     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
3808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3810     doc.ClearSelection2 True
3811     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
3812     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
3813     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3815     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
3816     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
3817     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
3818     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
3819     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3827     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3830     doc.ClearSelection2 True
3831     StartSketch "XY", Nothing, 0.0#
3832     p = LocalPoint(0.0#, 0.0#, 0.0#)
3833     q = p
3834     p(0) = p(0) - 0.01#
3835     p(1) = p(1) - 0.015#
3836     q(0) = q(0) + 0.01#
3837     q(1) = q(1) + 0.015#
3838     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3839     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3841     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3842     EndEntity
3843     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3844     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3845     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3849     doc.SketchManager.InsertSketch True
3850     Set feature = NewestFeature()
3851     Remember "0", feature
3852     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3855     doc.ClearSelection2 True
3856     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3858     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3860     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3861     Remember "1", feature
3862     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
3863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3865     doc.ClearSelection2 True
3866     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3868     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
3869     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3870     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3878     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3881     doc.ClearSelection2 True
3882     StartSketch "XY", Nothing, 0.0#
3883     p = LocalPoint(0.0#, 0.0#, 0.0#)
3884     q = p
3885     p(0) = p(0) - 0.01#
3886     p(1) = p(1) - 0.015#
3887     q(0) = q(0) + 0.01#
3888     q(1) = q(1) + 0.015#
3889     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3890     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3892     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3893     EndEntity
3894     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3895     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3896     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3898     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3900     doc.SketchManager.InsertSketch True
3901     Set feature = NewestFeature()
3902     Remember "0", feature
3903     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3906     doc.ClearSelection2 True
3907     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3909     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3911     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3912     Remember "1", feature
3913     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
3914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3916     doc.ClearSelection2 True
3917     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3919     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
3920     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3921     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3929     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3932     doc.ClearSelection2 True
3933     StartSketch "XY", Nothing, 0.0#
3934     p = LocalPoint(0.0#, 0.0#, 0.0#)
3935     q = p
3936     p(0) = p(0) - 0.01#
3937     p(1) = p(1) - 0.015#
3938     q(0) = q(0) + 0.01#
3939     q(1) = q(1) + 0.015#
3940     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3941     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3943     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3944     EndEntity
3945     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3946     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3947     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3949     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3951     doc.SketchManager.InsertSketch True
3952     Set feature = NewestFeature()
3953     Remember "0", feature
3954     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3957     doc.ClearSelection2 True
3958     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3960     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3962     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3963     Remember "1", feature
3964     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
3965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3967     doc.ClearSelection2 True
3968     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
3969     If swMajor >= 34 Then
3970         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3972         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3975         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
3977     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3978     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3989     doc.ClearSelection2 True
3990     StartSketch "XY", Nothing, 0.0#
3991     p = LocalPoint(0.0#, 0.0#, 0.0#)
3992     q = p
3993     p(0) = p(0) - 0.01#
3994     p(1) = p(1) - 0.015#
3995     q(0) = q(0) + 0.01#
3996     q(1) = q(1) + 0.015#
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
4010     Remember "0", feature
4011     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4014     doc.ClearSelection2 True
4015     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4017     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4019     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4020     Remember "1", feature
4021     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
4022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4024     doc.ClearSelection2 True
4025     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
4026     If swMajor >= 34 Then
4027         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4029         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4032         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
4034     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4035     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4043     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4046     doc.ClearSelection2 True
4047     StartSketch "XY", Nothing, 0.0#
4048     p = LocalPoint(0.0#, 0.0#, 0.0#)
4049     q = p
4050     p(0) = p(0) - 0.01#
4051     p(1) = p(1) - 0.015#
4052     q(0) = q(0) + 0.01#
4053     q(1) = q(1) + 0.015#
4054     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4055     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4057     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4058     EndEntity
4059     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4060     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4061     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4063     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4065     doc.SketchManager.InsertSketch True
4066     Set feature = NewestFeature()
4067     Remember "0", feature
4068     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4071     doc.ClearSelection2 True
4072     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4074     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4076     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4077     Remember "1", feature
4078     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
4079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4081     doc.ClearSelection2 True
4082     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
4083     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4084     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4092     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4095     doc.ClearSelection2 True
4096     StartSketch "XY", Nothing, 0.0#
4097     p = LocalPoint(0.0#, 0.0#, 0.0#)
4098     q = p
4099     p(0) = p(0) - 0.01#
4100     p(1) = p(1) - 0.015#
4101     q(0) = q(0) + 0.01#
4102     q(1) = q(1) + 0.015#
4103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4104     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4106     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4107     EndEntity
4108     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4109     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4110     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4112     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4114     doc.SketchManager.InsertSketch True
4115     Set feature = NewestFeature()
4116     Remember "0", feature
4117     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4120     doc.ClearSelection2 True
4121     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4123     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4125     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4126     Remember "1", feature
4127     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
4128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4130     doc.ClearSelection2 True
4131     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
4132     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4133     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4144     doc.ClearSelection2 True
4145     StartSketch "XY", Nothing, 0.0#
4146     p = LocalPoint(0.0#, 0.0#, 0.0#)
4147     q = p
4148     p(0) = p(0) - 0.01#
4149     p(1) = p(1) - 0.015#
4150     q(0) = q(0) + 0.01#
4151     q(1) = q(1) + 0.015#
4152     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4153     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4155     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4156     EndEntity
4157     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4158     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4159     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4161     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4163     doc.SketchManager.InsertSketch True
4164     Set feature = NewestFeature()
4165     Remember "0", feature
4166     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4169     doc.ClearSelection2 True
4170     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4172     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4174     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4175     Remember "1", feature
4176     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
4177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4179     doc.ClearSelection2 True
4180     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
4182     doc.InsertFeatureShell 0.0015#, False
4183     Set feature = NewestFeature()
4184     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
4186     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
4187     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4195     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4198     doc.ClearSelection2 True
4199     StartSketch "XY", Nothing, 0.0#
4200     p = LocalPoint(0.0#, 0.0#, 0.0#)
4201     q = p
4202     p(0) = p(0) - 0.01#
4203     p(1) = p(1) - 0.015#
4204     q(0) = q(0) + 0.01#
4205     q(1) = q(1) + 0.015#
4206     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4207     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4209     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4210     EndEntity
4211     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4212     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4213     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4215     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4217     doc.SketchManager.InsertSketch True
4218     Set feature = NewestFeature()
4219     Remember "0", feature
4220     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4223     doc.ClearSelection2 True
4224     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4226     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4228     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4229     Remember "1", feature
4230     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
4231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4233     doc.ClearSelection2 True
4234     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
4236     doc.InsertFeatureShell 0.002#, False
4237     Set feature = NewestFeature()
4238     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
4240     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
4241     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
4252     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4255     doc.ClearSelection2 True
4256     StartSketch "XY", Nothing, 0.0#
4257     p = LocalPoint(0.0#, 0.0#, 0.0#)
4258     q = LocalPoint(0.06#, 0.04#, 0.0#)
4259     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4260     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4262     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4263     EndEntity
4264     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4265     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4266     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4270     doc.SketchManager.InsertSketch True
4271     Set feature = NewestFeature()
4272     Remember "0", feature
4273     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4276     doc.ClearSelection2 True
4277     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4279     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4281     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4282     Remember "1", feature
4283     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4286     doc.ClearSelection2 True
4287     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
4288     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4290     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4291     Remember "hole", feature
4292     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
4293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4295     doc.ClearSelection2 True
4296     Set axis1 = WorldAxis(1, 0, 0)
4297     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4299     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4301     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4303     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
4304     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4306     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
4308     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
4309     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
4320     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4321     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4323     doc.ClearSelection2 True
4324     StartSketch "XY", Nothing, 0.0#
4325     p = LocalPoint(0.0#, 0.0#, 0.0#)
4326     q = LocalPoint(0.06#, 0.04#, 0.0#)
4327     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4328     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4330     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4331     EndEntity
4332     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4333     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4334     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4336     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4338     doc.SketchManager.InsertSketch True
4339     Set feature = NewestFeature()
4340     Remember "0", feature
4341     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4344     doc.ClearSelection2 True
4345     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4347     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4349     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4350     Remember "1", feature
4351     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4354     doc.ClearSelection2 True
4355     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
4356     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4358     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4359     Remember "hole", feature
4360     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
4361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4363     doc.ClearSelection2 True
4364     Set axis1 = WorldAxis(1, 0, 0)
4365     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4367     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4369     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4371     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
4372     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4374     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
4376     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
4377     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
4386     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4389     doc.ClearSelection2 True
4390     StartSketch "XY", Nothing, 0.0#
4391     p = LocalPoint(0.0#, 0.0#, 0.0#)
4392     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
4393     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4395     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
4396     EndEntity
4397     Require segment, "Sketch entity creation failed"
4398     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4400     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4402     doc.SketchManager.InsertSketch True
4403     Set feature = NewestFeature()
4404     Remember "0", feature
4405     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4408     doc.ClearSelection2 True
4409     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4411     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4413     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4414     Remember "1", feature
4415     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4418     doc.ClearSelection2 True
4419     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
4420     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4422     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4423     Remember "hole", feature
4424     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
4425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4427     doc.ClearSelection2 True
4428     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4430     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4432     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
4433     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4435     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
4437     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
4438     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
4447     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4450     doc.ClearSelection2 True
4451     StartSketch "XY", Nothing, 0.0#
4452     p = LocalPoint(0.0#, 0.0#, 0.0#)
4453     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
4454     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4456     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
4457     EndEntity
4458     Require segment, "Sketch entity creation failed"
4459     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4461     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4463     doc.SketchManager.InsertSketch True
4464     Set feature = NewestFeature()
4465     Remember "0", feature
4466     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4469     doc.ClearSelection2 True
4470     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4472     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4474     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4475     Remember "1", feature
4476     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4479     doc.ClearSelection2 True
4480     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
4481     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4483     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4484     Remember "hole", feature
4485     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
4486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4488     doc.ClearSelection2 True
4489     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4491     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4493     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
4494     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4496     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
4498     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
4499     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4507     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4510     doc.ClearSelection2 True
4511     StartSketch "XY", Nothing, 0.0#
4512     p = LocalPoint(0.0#, 0.0#, 0.0#)
4513     q = p
4514     p(0) = p(0) - 0.01#
4515     p(1) = p(1) - 0.015#
4516     q(0) = q(0) + 0.01#
4517     q(1) = q(1) + 0.015#
4518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4519     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4521     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4522     EndEntity
4523     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4524     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4525     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4529     doc.SketchManager.InsertSketch True
4530     Set feature = NewestFeature()
4531     Remember "0", feature
4532     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4535     doc.ClearSelection2 True
4536     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4538     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4540     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4541     Remember "1", feature
4542     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
4543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4545     doc.ClearSelection2 True
4546     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
4547     p = LocalPoint(0.0#, 0.015#, 0.005#)
4548     q = p
4549     p(0) = p(0) - 0.0025#
4550     p(1) = p(1) - 0.0025#
4551     q(0) = q(0) + 0.0025#
4552     q(1) = q(1) + 0.0025#
4553     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4554     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4556     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4557     EndEntity
4558     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4559     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4560     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4562     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4564     doc.SketchManager.InsertSketch True
4565     Set feature = NewestFeature()
4566     Remember "boss_profile", feature
4567     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
4568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4570     doc.ClearSelection2 True
4571     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4573     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4575     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
4576     Remember "boss", feature
4577     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
4578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4580     doc.ClearSelection2 True
4581     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
4583     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4585     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
4586     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4588     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
4590     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
4591     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4599     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4602     doc.ClearSelection2 True
4603     StartSketch "XY", Nothing, 0.0#
4604     p = LocalPoint(0.0#, 0.0#, 0.0#)
4605     q = p
4606     p(0) = p(0) - 0.01#
4607     p(1) = p(1) - 0.015#
4608     q(0) = q(0) + 0.01#
4609     q(1) = q(1) + 0.015#
4610     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4611     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4613     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4614     EndEntity
4615     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4616     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4617     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4621     doc.SketchManager.InsertSketch True
4622     Set feature = NewestFeature()
4623     Remember "0", feature
4624     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4627     doc.ClearSelection2 True
4628     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4630     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4632     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4633     Remember "1", feature
4634     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
4635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4637     doc.ClearSelection2 True
4638     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
4639     p = LocalPoint(0.0#, 0.015#, 0.005#)
4640     q = p
4641     p(0) = p(0) - 0.003#
4642     p(1) = p(1) - 0.0025#
4643     q(0) = q(0) + 0.003#
4644     q(1) = q(1) + 0.0025#
4645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4649     EndEntity
4650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4656     doc.SketchManager.InsertSketch True
4657     Set feature = NewestFeature()
4658     Remember "boss_profile", feature
4659     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
4660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4662     doc.ClearSelection2 True
4663     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4665     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4667     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
4668     Remember "boss", feature
4669     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
4670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4672     doc.ClearSelection2 True
4673     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
4675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4677     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
4678     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4680     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
4682     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
4683     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
4692     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
4693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4695     doc.ClearSelection2 True
4696     StartSketch "XY", Nothing, 0.0#
4697     p = LocalPoint(0.0#, 0.0#, 0.0#)
4698     q = LocalPoint(0.03#, 0.0#, 0.0#)
4699     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4700     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4702     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4703     EndEntity
4704     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4706     segment.ConstructionGeometry = False
4707     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4708     p = LocalPoint(0.03#, 0.0#, 0.0#)
4709     q = LocalPoint(0.04#, 0.01#, 0.0#)
4710     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
4711     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
4712     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
4714     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
4715     EndEntity
4716     Require segment, "Sketch entity creation failed"
4717     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
4718     p = LocalPoint(0.04#, 0.01#, 0.0#)
4719     q = LocalPoint(0.04#, 0.03#, 0.0#)
4720     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4721     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4723     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4724     EndEntity
4725     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4727     segment.ConstructionGeometry = False
4728     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4730     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4732     doc.SketchManager.InsertSketch True
4733     Set feature = NewestFeature()
4734     Remember "path", feature
4735     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4738     doc.ClearSelection2 True
4739     StartSketch "YZ", Nothing, 0.0#
4740     p = LocalPoint(0.0#, 0.0#, 0.0#)
4741     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
4742     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4744     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
4745     EndEntity
4746     Require segment, "Sketch entity creation failed"
4747     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4749     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4751     doc.SketchManager.InsertSketch True
4752     Set feature = NewestFeature()
4753     Remember "profile", feature
4754     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4757     doc.ClearSelection2 True
4758     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4760     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4761     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4763     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4765     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4766     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
4775     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
4776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4778     doc.ClearSelection2 True
4779     StartSketch "XY", Nothing, 0.0#
4780     p = LocalPoint(0.0#, 0.0#, 0.0#)
4781     q = LocalPoint(0.03#, 0.0#, 0.0#)
4782     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4783     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4785     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4786     EndEntity
4787     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4789     segment.ConstructionGeometry = False
4790     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4791     p = LocalPoint(0.03#, 0.0#, 0.0#)
4792     q = LocalPoint(0.04#, 0.01#, 0.0#)
4793     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
4794     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
4795     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
4797     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
4798     EndEntity
4799     Require segment, "Sketch entity creation failed"
4800     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
4801     p = LocalPoint(0.04#, 0.01#, 0.0#)
4802     q = LocalPoint(0.04#, 0.03#, 0.0#)
4803     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4804     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4806     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4807     EndEntity
4808     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4810     segment.ConstructionGeometry = False
4811     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4815     doc.SketchManager.InsertSketch True
4816     Set feature = NewestFeature()
4817     Remember "path", feature
4818     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4821     doc.ClearSelection2 True
4822     StartSketch "YZ", Nothing, 0.0#
4823     p = LocalPoint(0.0#, 0.0#, 0.0#)
4824     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
4825     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4827     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
4828     EndEntity
4829     Require segment, "Sketch entity creation failed"
4830     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4832     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4834     doc.SketchManager.InsertSketch True
4835     Set feature = NewestFeature()
4836     Remember "profile", feature
4837     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4840     doc.ClearSelection2 True
4841     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4843     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4844     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4846     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4848     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4849     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4858     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
4859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4861     doc.ClearSelection2 True
4862     StartSketch "XY", Nothing, 0.0#
4863     p = LocalPoint(0.0#, 0.0#, 0.0#)
4864     q = p
4865     p(0) = p(0) - 0.01#
4866     p(1) = p(1) - 0.01#
4867     q(0) = q(0) + 0.01#
4868     q(1) = q(1) + 0.01#
4869     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4870     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4872     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4873     EndEntity
4874     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4875     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4876     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4878     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4880     doc.SketchManager.InsertSketch True
4881     Set feature = NewestFeature()
4882     Remember "bottom", feature
4883     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
4884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4886     doc.ClearSelection2 True
4887     StartSketch "XY", Nothing, 0.03#
4888     p = LocalPoint(0.0#, 0.0#, 0.03#)
4889     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4890     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4892     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4893     EndEntity
4894     Require segment, "Sketch entity creation failed"
4895     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4897     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4899     doc.SketchManager.InsertSketch True
4900     Set feature = NewestFeature()
4901     Remember "top", feature
4902     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
4903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4905     doc.ClearSelection2 True
4906     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4908     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
4909     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4911     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
4913     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
4914     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4923     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
4924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4926     doc.ClearSelection2 True
4927     StartSketch "XY", Nothing, 0.0#
4928     p = LocalPoint(0.0#, 0.0#, 0.0#)
4929     q = p
4930     p(0) = p(0) - 0.01#
4931     p(1) = p(1) - 0.01#
4932     q(0) = q(0) + 0.01#
4933     q(1) = q(1) + 0.01#
4934     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4935     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4937     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4938     EndEntity
4939     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4940     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4941     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4943     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4945     doc.SketchManager.InsertSketch True
4946     Set feature = NewestFeature()
4947     Remember "bottom", feature
4948     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
4949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4951     doc.ClearSelection2 True
4952     StartSketch "XY", Nothing, 0.04#
4953     p = LocalPoint(0.0#, 0.0#, 0.04#)
4954     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4955     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4957     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4958     EndEntity
4959     Require segment, "Sketch entity creation failed"
4960     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4962     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4964     doc.SketchManager.InsertSketch True
4965     Set feature = NewestFeature()
4966     Remember "top", feature
4967     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
4968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4970     doc.ClearSelection2 True
4971     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4973     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
4974     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4976     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
4978     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
4979     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
4988     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
4989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4991     doc.ClearSelection2 True
4992     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
4994     Set feature = doc.FirstFeature()
4995     Remember "0", feature
4996     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
4997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4999     doc.ClearSelection2 True
5000     StartSketch "XY", Nothing, 0.0#
5001     p = LocalPoint(0.0#, 0.0#, 0.0#)
5002     q = p
5003     p(0) = p(0) - 0.01#
5004     p(1) = p(1) - 0.015#
5005     q(0) = q(0) + 0.01#
5006     q(1) = q(1) + 0.015#
5007     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5008     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5010     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5011     EndEntity
5012     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5013     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5014     Set widthDimension = lastDimension
5015     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5017     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5019     doc.SketchManager.InsertSketch True
5020     Set feature = NewestFeature()
5021     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
5022     Set widthDimension = Nothing
5023     Remember "1", feature
5024     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5027     doc.ClearSelection2 True
5028     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5030     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5032     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5033     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
5035     Set display = feature.GetFirstDisplayDimension()
5036     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
5038     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
5039     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
5048     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
5049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5051     doc.ClearSelection2 True
5052     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
5054     Set feature = doc.FirstFeature()
5055     Remember "0", feature
5056     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
5057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5059     doc.ClearSelection2 True
5060     StartSketch "XY", Nothing, 0.0#
5061     p = LocalPoint(0.0#, 0.0#, 0.0#)
5062     q = p
5063     p(0) = p(0) - 0.0125#
5064     p(1) = p(1) - 0.015#
5065     q(0) = q(0) + 0.0125#
5066     q(1) = q(1) + 0.015#
5067     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5068     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5070     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5071     EndEntity
5072     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5073     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5074     Set widthDimension = lastDimension
5075     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5077     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5079     doc.SketchManager.InsertSketch True
5080     Set feature = NewestFeature()
5081     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
5082     Set widthDimension = Nothing
5083     Remember "1", feature
5084     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5085     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5087     doc.ClearSelection2 True
5088     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5090     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5092     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5093     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
5095     Set display = feature.GetFirstDisplayDimension()
5096     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
5098     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
5099     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5106     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
5107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5109     doc.ClearSelection2 True
5110     StartSketch "XY", Nothing, 0.015#
5111     p = LocalPoint(0.0#, 0.0#, 0.015#)
5112     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5113     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5115     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5116     EndEntity
5117     Require segment, "Sketch entity creation failed"
5118     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5120     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5122     doc.SketchManager.InsertSketch True
5123     Set feature = NewestFeature()
5124     Remember "0", feature
5125     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5128     doc.ClearSelection2 True
5129     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5131     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5133     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5134     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
5142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5144     doc.ClearSelection2 True
5145     StartSketch "XY", Nothing, 0.02#
5146     p = LocalPoint(0.0#, 0.0#, 0.02#)
5147     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5148     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5150     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5151     EndEntity
5152     Require segment, "Sketch entity creation failed"
5153     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5155     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5157     doc.SketchManager.InsertSketch True
5158     Set feature = NewestFeature()
5159     Remember "0", feature
5160     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5163     doc.ClearSelection2 True
5164     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5166     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5168     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5169     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
5177     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
5178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5182     doc.SketchManager.Insert3DSketch True
5183     p = Array(0.0#, 0.0#, 0.0#)
5184     q = Array(0.02#, 0.0#, 0.0#)
5185     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5186     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5188     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5189     EndEntity
5190     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5192     segment.ConstructionGeometry = False
5193     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5194     p = Array(0.02#, 0.0#, 0.0#)
5195     q = Array(0.02#, 0.02#, 0.01#)
5196     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5197     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5199     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5200     EndEntity
5201     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5203     segment.ConstructionGeometry = False
5204     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5206     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5208     doc.SketchManager.Insert3DSketch True
5209     Set feature = NewestFeature()
5210     Remember "path", feature
5211     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5214     doc.ClearSelection2 True
5215     StartSketch "YZ", Nothing, 0.0#
5216     p = LocalPoint(0.0#, 0.0#, 0.0#)
5217     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
5218     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5220     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
5221     EndEntity
5222     Require segment, "Sketch entity creation failed"
5223     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5225     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5227     doc.SketchManager.InsertSketch True
5228     Set feature = NewestFeature()
5229     Remember "profile", feature
5230     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5233     doc.ClearSelection2 True
5234     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5236     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5237     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5239     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5241     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5242     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
5250     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
5251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5253     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5255     doc.SketchManager.Insert3DSketch True
5256     p = Array(0.0#, 0.0#, 0.0#)
5257     q = Array(0.02#, 0.0#, 0.0#)
5258     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5259     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5261     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5262     EndEntity
5263     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5265     segment.ConstructionGeometry = False
5266     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5267     p = Array(0.02#, 0.0#, 0.0#)
5268     q = Array(0.02#, 0.02#, 0.015#)
5269     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5270     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5272     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5273     EndEntity
5274     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5276     segment.ConstructionGeometry = False
5277     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5279     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5281     doc.SketchManager.Insert3DSketch True
5282     Set feature = NewestFeature()
5283     Remember "path", feature
5284     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5287     doc.ClearSelection2 True
5288     StartSketch "YZ", Nothing, 0.0#
5289     p = LocalPoint(0.0#, 0.0#, 0.0#)
5290     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
5291     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5293     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
5294     EndEntity
5295     Require segment, "Sketch entity creation failed"
5296     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5298     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5300     doc.SketchManager.InsertSketch True
5301     Set feature = NewestFeature()
5302     Remember "profile", feature
5303     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5306     doc.ClearSelection2 True
5307     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5309     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5310     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5312     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5314     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5315     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5324     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5327     doc.ClearSelection2 True
5328     StartSketch "XY", Nothing, 0.0#
5329     p = LocalPoint(0.0#, 0.0#, 0.0#)
5330     q = p
5331     p(0) = p(0) - 0.01#
5332     p(1) = p(1) - 0.015#
5333     q(0) = q(0) + 0.01#
5334     q(1) = q(1) + 0.015#
5335     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5336     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5338     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5339     EndEntity
5340     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5341     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5342     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5344     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5346     doc.SketchManager.InsertSketch True
5347     Set feature = NewestFeature()
5348     Remember "0", feature
5349     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5352     doc.ClearSelection2 True
5353     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5355     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5357     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5358     Remember "1", feature
5359     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
5360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5362     doc.ClearSelection2 True
5363     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
5365     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
5367     doc.GraphicsRedraw2
5368     Set feature = lastFeature
5369     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5378     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5381     doc.ClearSelection2 True
5382     StartSketch "XY", Nothing, 0.0#
5383     p = LocalPoint(0.0#, 0.0#, 0.0#)
5384     q = p
5385     p(0) = p(0) - 0.01#
5386     p(1) = p(1) - 0.015#
5387     q(0) = q(0) + 0.01#
5388     q(1) = q(1) + 0.015#
5389     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5390     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5392     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5393     EndEntity
5394     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5395     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5396     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5398     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5400     doc.SketchManager.InsertSketch True
5401     Set feature = NewestFeature()
5402     Remember "0", feature
5403     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5406     doc.ClearSelection2 True
5407     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5409     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5411     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5412     Remember "1", feature
5413     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
5414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5416     doc.ClearSelection2 True
5417     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
5419     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
5421     doc.GraphicsRedraw2
5422     Set feature = lastFeature
5423     Remember "2", feature
5424     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
5425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5427     doc.ClearSelection2 True
5428     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
5430     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
5432     doc.GraphicsRedraw2
5433     Set feature = lastFeature
5434     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5441     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5444     doc.ClearSelection2 True
5445     StartSketch "XY", Nothing, 0.0#
5446     p = LocalPoint(0.0#, 0.0#, 0.0#)
5447     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
5448     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5450     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
5451     EndEntity
5452     Require segment, "Sketch entity creation failed"
5453     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5455     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5457     doc.SketchManager.InsertSketch True
5458     Set feature = NewestFeature()
5459     Remember "0", feature
5460     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5463     doc.ClearSelection2 True
5464     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5466     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5468     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5469     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5477     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5480     doc.ClearSelection2 True
5481     StartSketch "XY", Nothing, 0.0#
5482     p = LocalPoint(0.0#, 0.0#, 0.0#)
5483     q = LocalPoint(0.1#, 0.06#, 0.0#)
5484     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5485     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5487     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5488     EndEntity
5489     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5490     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5491     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5493     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5495     doc.SketchManager.InsertSketch True
5496     Set feature = NewestFeature()
5497     Remember "0", feature
5498     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5501     doc.ClearSelection2 True
5502     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5503     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5511     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5514     doc.ClearSelection2 True
5515     StartSketch "XY", Nothing, 0.0#
5516     p = LocalPoint(0.0#, 0.0#, 0.0#)
5517     q = LocalPoint(0.1#, 0.06#, 0.0#)
5518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5519     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5521     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5522     EndEntity
5523     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5524     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5525     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5529     doc.SketchManager.InsertSketch True
5530     Set feature = NewestFeature()
5531     Remember "0", feature
5532     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5535     doc.ClearSelection2 True
5536     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
5537     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5546     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5549     doc.ClearSelection2 True
5550     StartSketch "XY", Nothing, 0.0#
5551     p = LocalPoint(0.0#, 0.0#, 0.0#)
5552     q = LocalPoint(0.1#, 0.06#, 0.0#)
5553     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5554     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5556     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5557     EndEntity
5558     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5559     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5560     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5562     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5564     doc.SketchManager.InsertSketch True
5565     Set feature = NewestFeature()
5566     Remember "0", feature
5567     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5570     doc.ClearSelection2 True
5571     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5572     Remember "1", feature
5573     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5576     doc.ClearSelection2 True
5577     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5578     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5579     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5588     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5591     doc.ClearSelection2 True
5592     StartSketch "XY", Nothing, 0.0#
5593     p = LocalPoint(0.0#, 0.0#, 0.0#)
5594     q = LocalPoint(0.1#, 0.06#, 0.0#)
5595     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5596     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5598     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5599     EndEntity
5600     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5601     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5602     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5604     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5606     doc.SketchManager.InsertSketch True
5607     Set feature = NewestFeature()
5608     Remember "0", feature
5609     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5612     doc.ClearSelection2 True
5613     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5614     Remember "1", feature
5615     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5618     doc.ClearSelection2 True
5619     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5620     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5621     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5630     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5631     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5633     doc.ClearSelection2 True
5634     StartSketch "XY", Nothing, 0.0#
5635     p = LocalPoint(0.0#, 0.0#, 0.0#)
5636     q = LocalPoint(0.1#, 0.06#, 0.0#)
5637     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5638     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5640     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5641     EndEntity
5642     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5643     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5644     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5646     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5648     doc.SketchManager.InsertSketch True
5649     Set feature = NewestFeature()
5650     Remember "0", feature
5651     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5654     doc.ClearSelection2 True
5655     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5656     Remember "1", feature
5657     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5660     doc.ClearSelection2 True
5661     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5662     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5663     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5672     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5675     doc.ClearSelection2 True
5676     StartSketch "XY", Nothing, 0.0#
5677     p = LocalPoint(0.0#, 0.0#, 0.0#)
5678     q = LocalPoint(0.1#, 0.06#, 0.0#)
5679     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5680     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5682     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5683     EndEntity
5684     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5685     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5686     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5688     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5690     doc.SketchManager.InsertSketch True
5691     Set feature = NewestFeature()
5692     Remember "0", feature
5693     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5696     doc.ClearSelection2 True
5697     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5698     Remember "1", feature
5699     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5702     doc.ClearSelection2 True
5703     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5704     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5705     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5714     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5717     doc.ClearSelection2 True
5718     StartSketch "XY", Nothing, 0.0#
5719     p = LocalPoint(0.0#, 0.0#, 0.0#)
5720     q = LocalPoint(0.1#, 0.06#, 0.0#)
5721     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5722     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5724     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5725     EndEntity
5726     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5727     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5728     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5730     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5732     doc.SketchManager.InsertSketch True
5733     Set feature = NewestFeature()
5734     Remember "0", feature
5735     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5738     doc.ClearSelection2 True
5739     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5740     Remember "1", feature
5741     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5744     doc.ClearSelection2 True
5745     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5746     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
5747     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
5757     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5760     doc.ClearSelection2 True
5761     StartSketch "XY", Nothing, 0.0#
5762     p = LocalPoint(0.0#, 0.0#, 0.0#)
5763     q = LocalPoint(0.1#, 0.06#, 0.0#)
5764     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5765     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5767     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5768     EndEntity
5769     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5770     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5771     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5773     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5775     doc.SketchManager.InsertSketch True
5776     Set feature = NewestFeature()
5777     Remember "0", feature
5778     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5781     doc.ClearSelection2 True
5782     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5783     Remember "1", feature
5784     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5787     doc.ClearSelection2 True
5788     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5789     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
5790     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5791     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
5801     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5804     doc.ClearSelection2 True
5805     StartSketch "XY", Nothing, 0.0#
5806     p = LocalPoint(0.0#, 0.0#, 0.0#)
5807     q = LocalPoint(0.1#, 0.06#, 0.0#)
5808     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5809     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5811     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5812     EndEntity
5813     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5814     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5815     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5817     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5819     doc.SketchManager.InsertSketch True
5820     Set feature = NewestFeature()
5821     Remember "0", feature
5822     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5825     doc.ClearSelection2 True
5826     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5827     Remember "1", feature
5828     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5831     doc.ClearSelection2 True
5832     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5833     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
5834     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5835     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5844     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5847     doc.ClearSelection2 True
5848     StartSketch "XY", Nothing, 0.0#
5849     p = LocalPoint(0.0#, 0.0#, 0.0#)
5850     q = LocalPoint(0.1#, 0.06#, 0.0#)
5851     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5852     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5854     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5855     EndEntity
5856     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5857     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5858     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5860     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5862     doc.SketchManager.InsertSketch True
5863     Set feature = NewestFeature()
5864     Remember "0", feature
5865     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5868     doc.ClearSelection2 True
5869     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5870     Remember "1", feature
5871     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5874     doc.ClearSelection2 True
5875     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5876     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
5877     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5890     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5893     doc.ClearSelection2 True
5894     StartSketch "XY", Nothing, 0.0#
5895     p = LocalPoint(0.0#, 0.0#, 0.0#)
5896     q = LocalPoint(0.1#, 0.06#, 0.0#)
5897     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5898     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5900     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5901     EndEntity
5902     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5903     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5904     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5908     doc.SketchManager.InsertSketch True
5909     Set feature = NewestFeature()
5910     Remember "0", feature
5911     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5914     doc.ClearSelection2 True
5915     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5916     Remember "1", feature
5917     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5920     doc.ClearSelection2 True
5921     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5922     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5923     Set flangeEdges(0) = segment
5924     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5925     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5926     Set flangeEdges(1) = segment
5927     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5928     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
5929     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
5930     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5939     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5942     doc.ClearSelection2 True
5943     StartSketch "XY", Nothing, 0.0#
5944     p = LocalPoint(0.0#, 0.0#, 0.0#)
5945     q = LocalPoint(0.1#, 0.06#, 0.0#)
5946     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5947     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5949     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5950     EndEntity
5951     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5952     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5953     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5955     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5957     doc.SketchManager.InsertSketch True
5958     Set feature = NewestFeature()
5959     Remember "0", feature
5960     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5963     doc.ClearSelection2 True
5964     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5965     Remember "1", feature
5966     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5969     doc.ClearSelection2 True
5970     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5971     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5972     Set flangeEdges(0) = segment
5973     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5974     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5975     Set flangeEdges(1) = segment
5976     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5977     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
5978     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
5979     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5988     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5991     doc.ClearSelection2 True
5992     StartSketch "XY", Nothing, 0.0#
5993     p = LocalPoint(0.0#, 0.0#, 0.0#)
5994     q = LocalPoint(0.1#, 0.06#, 0.0#)
5995     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5996     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5998     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5999     EndEntity
6000     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6001     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6002     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6004     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6006     doc.SketchManager.InsertSketch True
6007     Set feature = NewestFeature()
6008     Remember "0", feature
6009     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6012     doc.ClearSelection2 True
6013     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6014     Remember "1", feature
6015     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6018     doc.ClearSelection2 True
6019     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6020     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6021     Set flangeEdges(0) = segment
6022     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6023     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6024     Set flangeEdges(1) = segment
6025     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6026     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6027     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
6028     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6037     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6040     doc.ClearSelection2 True
6041     StartSketch "XY", Nothing, 0.0#
6042     p = LocalPoint(0.0#, 0.0#, 0.0#)
6043     q = LocalPoint(0.1#, 0.06#, 0.0#)
6044     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6045     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6047     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6048     EndEntity
6049     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6050     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6051     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6055     doc.SketchManager.InsertSketch True
6056     Set feature = NewestFeature()
6057     Remember "0", feature
6058     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6061     doc.ClearSelection2 True
6062     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6063     Remember "1", feature
6064     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6067     doc.ClearSelection2 True
6068     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6069     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6070     Set flangeEdges(0) = segment
6071     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6072     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6073     Set flangeEdges(1) = segment
6074     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6075     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6076     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
6077     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6086     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6089     doc.ClearSelection2 True
6090     StartSketch "XY", Nothing, 0.0#
6091     p = LocalPoint(0.0#, 0.0#, 0.0#)
6092     q = LocalPoint(0.1#, 0.06#, 0.0#)
6093     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6094     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6096     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6097     EndEntity
6098     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6099     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6100     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6102     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6104     doc.SketchManager.InsertSketch True
6105     Set feature = NewestFeature()
6106     Remember "0", feature
6107     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6110     doc.ClearSelection2 True
6111     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6112     Remember "1", feature
6113     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6116     doc.ClearSelection2 True
6117     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6118     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6119     Set flangeEdges(0) = segment
6120     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6121     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6122     Set flangeEdges(1) = segment
6123     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6124     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
6125     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
6126     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6135     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6138     doc.ClearSelection2 True
6139     StartSketch "XY", Nothing, 0.0#
6140     p = LocalPoint(0.0#, 0.0#, 0.0#)
6141     q = LocalPoint(0.1#, 0.06#, 0.0#)
6142     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6143     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6145     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6146     EndEntity
6147     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6148     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6149     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6151     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6153     doc.SketchManager.InsertSketch True
6154     Set feature = NewestFeature()
6155     Remember "0", feature
6156     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6159     doc.ClearSelection2 True
6160     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6161     Remember "1", feature
6162     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6165     doc.ClearSelection2 True
6166     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6167     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6168     Set flangeEdges(0) = segment
6169     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6170     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6171     Set flangeEdges(1) = segment
6172     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6173     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
6174     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6175     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6187     doc.ClearSelection2 True
6188     StartSketch "XY", Nothing, 0.0#
6189     p = LocalPoint(0.0#, 0.0#, 0.0#)
6190     q = LocalPoint(0.1#, 0.06#, 0.0#)
6191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6195     EndEntity
6196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6202     doc.SketchManager.InsertSketch True
6203     Set feature = NewestFeature()
6204     Remember "0", feature
6205     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6208     doc.ClearSelection2 True
6209     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6210     Remember "1", feature
6211     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6214     doc.ClearSelection2 True
6215     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6216     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6217     Remember "2", feature
6218     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6221     doc.ClearSelection2 True
6222     p = Array(0.05#, 0.06#, 0.022#)
6223     p(2) = FlangeTop(p(2), 2, 1)
6224     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
6225     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6234     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6237     doc.ClearSelection2 True
6238     StartSketch "XY", Nothing, 0.0#
6239     p = LocalPoint(0.0#, 0.0#, 0.0#)
6240     q = LocalPoint(0.1#, 0.06#, 0.0#)
6241     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6242     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6244     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6245     EndEntity
6246     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6247     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6248     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6250     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6252     doc.SketchManager.InsertSketch True
6253     Set feature = NewestFeature()
6254     Remember "0", feature
6255     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6258     doc.ClearSelection2 True
6259     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6260     Remember "1", feature
6261     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6264     doc.ClearSelection2 True
6265     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6266     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6267     Remember "2", feature
6268     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6271     doc.ClearSelection2 True
6272     p = Array(0.05#, 0.06#, 0.022#)
6273     p(2) = FlangeTop(p(2), 2, 1)
6274     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
6275     Remember "3", feature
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
6296     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6299     doc.ClearSelection2 True
6300     StartSketch "XY", Nothing, 0.0#
6301     p = LocalPoint(0.0#, 0.0#, 0.0#)
6302     q = LocalPoint(0.1#, 0.06#, 0.0#)
6303     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6304     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6306     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6307     EndEntity
6308     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6309     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6310     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6314     doc.SketchManager.InsertSketch True
6315     Set feature = NewestFeature()
6316     Remember "0", feature
6317     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6320     doc.ClearSelection2 True
6321     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6322     Remember "1", feature
6323     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6326     doc.ClearSelection2 True
6327     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6328     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6329     Remember "2", feature
6330     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6333     doc.ClearSelection2 True
6334     p = Array(0.05#, 0.06#, 0.022#)
6335     p(2) = FlangeTop(p(2), 2, 1)
6336     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
6337     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6346     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6349     doc.ClearSelection2 True
6350     StartSketch "XY", Nothing, 0.0#
6351     p = LocalPoint(0.0#, 0.0#, 0.0#)
6352     q = LocalPoint(0.1#, 0.06#, 0.0#)
6353     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6354     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6356     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6357     EndEntity
6358     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6359     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6360     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6362     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6364     doc.SketchManager.InsertSketch True
6365     Set feature = NewestFeature()
6366     Remember "0", feature
6367     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6370     doc.ClearSelection2 True
6371     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6372     Remember "1", feature
6373     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6376     doc.ClearSelection2 True
6377     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6378     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6379     Remember "2", feature
6380     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6383     doc.ClearSelection2 True
6384     p = Array(0.05#, 0.06#, 0.022#)
6385     p(2) = FlangeTop(p(2), 2, 1)
6386     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
6387     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6396     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6399     doc.ClearSelection2 True
6400     StartSketch "XY", Nothing, 0.0#
6401     p = LocalPoint(0.0#, 0.0#, 0.0#)
6402     q = LocalPoint(0.1#, 0.06#, 0.0#)
6403     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6404     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6406     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6407     EndEntity
6408     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6409     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6410     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6412     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6414     doc.SketchManager.InsertSketch True
6415     Set feature = NewestFeature()
6416     Remember "0", feature
6417     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6420     doc.ClearSelection2 True
6421     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6422     Remember "1", feature
6423     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6426     doc.ClearSelection2 True
6427     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6428     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6429     Set flangeEdges(0) = segment
6430     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6431     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6432     Set flangeEdges(1) = segment
6433     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6434     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6435     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6436     Remember "2", feature
6437     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6440     doc.ClearSelection2 True
6441     Set feature = FoldedFlatPattern()
6442     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6451     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6454     doc.ClearSelection2 True
6455     StartSketch "XY", Nothing, 0.0#
6456     p = LocalPoint(0.0#, 0.0#, 0.0#)
6457     q = LocalPoint(0.1#, 0.06#, 0.0#)
6458     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6459     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6461     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6462     EndEntity
6463     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6464     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6465     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6467     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6469     doc.SketchManager.InsertSketch True
6470     Set feature = NewestFeature()
6471     Remember "0", feature
6472     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6475     doc.ClearSelection2 True
6476     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6477     Remember "1", feature
6478     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6481     doc.ClearSelection2 True
6482     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6483     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
6484     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6493     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6496     doc.ClearSelection2 True
6497     StartSketch "XY", Nothing, 0.0#
6498     p = LocalPoint(0.0#, 0.0#, 0.0#)
6499     q = LocalPoint(0.1#, 0.06#, 0.0#)
6500     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6501     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6503     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6504     EndEntity
6505     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6506     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6507     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6509     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6511     doc.SketchManager.InsertSketch True
6512     Set feature = NewestFeature()
6513     Remember "0", feature
6514     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6517     doc.ClearSelection2 True
6518     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6519     Remember "1", feature
6520     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6523     doc.ClearSelection2 True
6524     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6525     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
6526     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6535     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6538     doc.ClearSelection2 True
6539     StartSketch "XY", Nothing, 0.0#
6540     p = LocalPoint(0.0#, 0.0#, 0.0#)
6541     q = LocalPoint(0.1#, 0.06#, 0.0#)
6542     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6543     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6545     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6546     EndEntity
6547     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6548     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6549     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6551     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6553     doc.SketchManager.InsertSketch True
6554     Set feature = NewestFeature()
6555     Remember "0", feature
6556     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6559     doc.ClearSelection2 True
6560     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6561     Remember "1", feature
6562     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6565     doc.ClearSelection2 True
6566     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6567     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
6568     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6577     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6580     doc.ClearSelection2 True
6581     StartSketch "XY", Nothing, 0.0#
6582     p = LocalPoint(0.0#, 0.0#, 0.0#)
6583     q = LocalPoint(0.1#, 0.06#, 0.0#)
6584     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6585     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6587     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6588     EndEntity
6589     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6590     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6591     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6593     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6595     doc.SketchManager.InsertSketch True
6596     Set feature = NewestFeature()
6597     Remember "0", feature
6598     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6601     doc.ClearSelection2 True
6602     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6603     Remember "1", feature
6604     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6607     doc.ClearSelection2 True
6608     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6609     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
6610     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6618     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6621     doc.ClearSelection2 True
6622     StartSketch "XY", Nothing, 0.0#
6623     p = LocalPoint(0.0#, 0.0#, 0.0#)
6624     q = LocalPoint(0.1#, 0.06#, 0.0#)
6625     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6626     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6628     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6629     EndEntity
6630     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6631     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6632     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6636     doc.SketchManager.InsertSketch True
6637     Set feature = NewestFeature()
6638     Remember "0", feature
6639     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6642     doc.ClearSelection2 True
6643     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6644     Remember "1", feature
6645     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6648     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6650     doc.ClearSelection2 True
6651     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
6652     Set feature = BreakCornerFeature(0.003#)
6653     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6661     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6664     doc.ClearSelection2 True
6665     StartSketch "XY", Nothing, 0.0#
6666     p = LocalPoint(0.0#, 0.0#, 0.0#)
6667     q = LocalPoint(0.1#, 0.06#, 0.0#)
6668     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6669     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6671     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6672     EndEntity
6673     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6674     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6675     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6677     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6679     doc.SketchManager.InsertSketch True
6680     Set feature = NewestFeature()
6681     Remember "0", feature
6682     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6685     doc.ClearSelection2 True
6686     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6687     Remember "1", feature
6688     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6691     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6693     doc.ClearSelection2 True
6694     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
6695     Set feature = BreakCornerFeature(0.005#)
6696     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6704     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6707     doc.ClearSelection2 True
6708     StartSketch "XY", Nothing, 0.0#
6709     p = LocalPoint(0.0#, 0.0#, 0.0#)
6710     q = LocalPoint(0.1#, 0.06#, 0.0#)
6711     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6712     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6714     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6715     EndEntity
6716     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6717     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6718     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6720     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6722     doc.SketchManager.InsertSketch True
6723     Set feature = NewestFeature()
6724     Remember "0", feature
6725     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6728     doc.ClearSelection2 True
6729     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6730     Remember "1", feature
6731     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6734     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6736     doc.ClearSelection2 True
6737     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
6738     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
6739     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
6740     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
6741     Set feature = BreakCornerFeature(0.003#)
6742     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6751     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6754     doc.ClearSelection2 True
6755     StartSketch "XY", Nothing, 0.0#
6756     p = LocalPoint(0.0#, 0.0#, 0.0#)
6757     q = LocalPoint(0.1#, 0.06#, 0.0#)
6758     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6759     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6761     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6762     EndEntity
6763     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6764     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6765     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6767     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6769     doc.SketchManager.InsertSketch True
6770     Set feature = NewestFeature()
6771     Remember "0", feature
6772     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6775     doc.ClearSelection2 True
6776     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6777     Remember "1", feature
6778     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6781     doc.ClearSelection2 True
6782     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6783     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6785     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6786     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6797     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6800     doc.ClearSelection2 True
6801     StartSketch "XY", Nothing, 0.0#
6802     p = LocalPoint(0.0#, 0.0#, 0.0#)
6803     q = LocalPoint(0.1#, 0.06#, 0.0#)
6804     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6805     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6807     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6808     EndEntity
6809     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6810     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6811     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6815     doc.SketchManager.InsertSketch True
6816     Set feature = NewestFeature()
6817     Remember "0", feature
6818     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6821     doc.ClearSelection2 True
6822     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6823     Remember "1", feature
6824     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6827     doc.ClearSelection2 True
6828     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6829     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6831     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6832     Remember "hole", feature
6833     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
6834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6836     doc.ClearSelection2 True
6837     Set axis1 = WorldAxis(1, 0, 0)
6838     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6840     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6842     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6844     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6845     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6847     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6849     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
6850     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6861     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6864     doc.ClearSelection2 True
6865     StartSketch "XY", Nothing, 0.0#
6866     p = LocalPoint(0.0#, 0.0#, 0.0#)
6867     q = LocalPoint(0.1#, 0.06#, 0.0#)
6868     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6869     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6871     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6872     EndEntity
6873     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6874     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6875     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6877     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6879     doc.SketchManager.InsertSketch True
6880     Set feature = NewestFeature()
6881     Remember "0", feature
6882     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6885     doc.ClearSelection2 True
6886     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6887     Remember "1", feature
6888     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6891     doc.ClearSelection2 True
6892     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6893     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6895     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6896     Remember "hole", feature
6897     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
6898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6900     doc.ClearSelection2 True
6901     Set axis1 = WorldAxis(1, 0, 0)
6902     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6906     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6908     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6909     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6911     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6913     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
6914     Remember "pattern", feature
6915     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
6916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6918     doc.ClearSelection2 True
6919     Set feature = ReferencePlane("YZ", 0.05#)
6920     Remember "4", feature
6921     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
6922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6924     doc.ClearSelection2 True
6925     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
6927     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6929     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6930     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6932     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
6933     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6935     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6937     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6938     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6949     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6952     doc.ClearSelection2 True
6953     StartSketch "XY", Nothing, 0.0#
6954     p = LocalPoint(0.0#, 0.0#, 0.0#)
6955     q = LocalPoint(0.1#, 0.06#, 0.0#)
6956     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6957     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6959     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6960     EndEntity
6961     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6962     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6963     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6965     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6967     doc.SketchManager.InsertSketch True
6968     Set feature = NewestFeature()
6969     Remember "0", feature
6970     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6973     doc.ClearSelection2 True
6974     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6975     Remember "1", feature
6976     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6979     doc.ClearSelection2 True
6980     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6981     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6983     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6984     Remember "hole", feature
6985     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
6986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6988     doc.ClearSelection2 True
6989     Set axis1 = WorldAxis(1, 0, 0)
6990     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6994     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6996     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6997     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6999     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7001     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7002     Remember "pattern", feature
7003     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
7004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7006     doc.ClearSelection2 True
7007     Set feature = ReferencePlane("YZ", 0.05#)
7008     Remember "4", feature
7009     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
7010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7012     doc.ClearSelection2 True
7013     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
7015     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7017     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7018     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7020     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
7021     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7023     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7025     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7026     Remember "5", feature
7027     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7030     doc.ClearSelection2 True
7031     Set feature = FoldedFlatPattern()
7032     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
7038     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7039     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7041     doc.ClearSelection2 True
7042     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7043     Set feature = InsertComponent("P01a", "block", transform, True)
7044     Remember "0", feature
7045     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7048     doc.ClearSelection2 True
7049     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7050     Set feature = InsertComponent("P02a", "ring", transform, False)
7051     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
7057     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7060     doc.ClearSelection2 True
7061     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7062     Set feature = InsertComponent("P01a", "block", transform, True)
7063     Remember "0", feature
7064     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7067     doc.ClearSelection2 True
7068     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7069     Set feature = InsertComponent("P02a", "ring", transform, False)
7070     Remember "1", feature
7071     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
7072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7074     doc.ClearSelection2 True
7075     Set feature = components("block")
7076     Ground feature, False
7077     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
7083     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7086     doc.ClearSelection2 True
7087     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7088     Set feature = InsertComponent("P01a", "block", transform, True)
7089     Remember "0", feature
7090     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7093     doc.ClearSelection2 True
7094     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7095     Set feature = InsertComponent("P02a", "ring", transform, False)
7096     Remember "1", feature
7097     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
7098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7100     doc.ClearSelection2 True
7101     Set feature = components("ring")
7102     Ground feature, True
7103     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
7109     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7112     doc.ClearSelection2 True
7113     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7114     Set feature = InsertComponent("P01a", "block", transform, True)
7115     Remember "0", feature
7116     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7119     doc.ClearSelection2 True
7120     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7121     Set feature = InsertComponent("P02a", "ring", transform, False)
7122     Remember "1", feature
7123     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
7124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7126     doc.ClearSelection2 True
7127     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
7129     feature.Visible = 0
7130     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
7136     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7139     doc.ClearSelection2 True
7140     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7141     Set feature = InsertComponent("P01a", "block", transform, True)
7142     Remember "0", feature
7143     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7146     doc.ClearSelection2 True
7147     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7148     Set feature = InsertComponent("P02a", "ring", transform, False)
7149     Remember "1", feature
7150     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
7151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7153     doc.ClearSelection2 True
7154     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
7156     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
7157     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
7163     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
7167     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7168     Set feature = InsertComponent("P01a", "block", transform, True)
7169     Remember "0", feature
7170     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7175     Set feature = InsertComponent("P02a", "ring", transform, False)
7176     Remember "1", feature
7177     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7182     doc.ClearSelection2 True
7183     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7184     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7185     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7186     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
7192     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7195     doc.ClearSelection2 True
7196     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7197     Set feature = InsertComponent("P01a", "block", transform, True)
7198     Remember "0", feature
7199     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7202     doc.ClearSelection2 True
7203     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7204     Set feature = InsertComponent("P02a", "ring", transform, False)
7205     Remember "1", feature
7206     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7209     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7211     doc.ClearSelection2 True
7212     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7213     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7214     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7215     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
7221     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7224     doc.ClearSelection2 True
7225     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7226     Set feature = InsertComponent("P01a", "block", transform, True)
7227     Remember "0", feature
7228     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7231     doc.ClearSelection2 True
7232     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7233     Set feature = InsertComponent("P02a", "ring", transform, False)
7234     Remember "1", feature
7235     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7238     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7240     doc.ClearSelection2 True
7241     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7242     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
7243     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7244     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
7250     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7253     doc.ClearSelection2 True
7254     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7255     Set feature = InsertComponent("P01a", "block", transform, True)
7256     Remember "0", feature
7257     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7260     doc.ClearSelection2 True
7261     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7262     Set feature = InsertComponent("P02a", "ring", transform, False)
7263     Remember "1", feature
7264     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7267     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7269     doc.ClearSelection2 True
7270     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7271     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
7272     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7273     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
7279     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7282     doc.ClearSelection2 True
7283     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7284     Set feature = InsertComponent("P01a", "block", transform, True)
7285     Remember "0", feature
7286     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7289     doc.ClearSelection2 True
7290     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7291     Set feature = InsertComponent("P02a", "ring", transform, False)
7292     Remember "1", feature
7293     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7298     doc.ClearSelection2 True
7299     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
7300     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
7301     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
7302     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
7308     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7311     doc.ClearSelection2 True
7312     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7313     Set feature = InsertComponent("P01a", "block", transform, True)
7314     Remember "0", feature
7315     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7318     doc.ClearSelection2 True
7319     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7320     Set feature = InsertComponent("P02a", "ring", transform, False)
7321     Remember "1", feature
7322     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7325     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7327     doc.ClearSelection2 True
7328     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
7329     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
7330     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
7331     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
7337     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7340     doc.ClearSelection2 True
7341     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7342     Set feature = InsertComponent("P03a", "P03a", transform, True)
7343     Remember "0", feature
7344     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
7348     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7349     Set feature = InsertComponent("P16a", "P16a", transform, False)
7350     Remember "1", feature
7351     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7354     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7356     doc.ClearSelection2 True
7357     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
7358     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
7359     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7361     doc.ClearSelection2 True
7362     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
7363     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
7364     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7365     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
7371     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7372     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7374     doc.ClearSelection2 True
7375     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7376     Set feature = InsertComponent("P03a", "P03a", transform, True)
7377     Remember "0", feature
7378     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7381     doc.ClearSelection2 True
7382     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7383     Set feature = InsertComponent("P16a", "P16a", transform, False)
7384     Remember "1", feature
7385     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7388     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7390     doc.ClearSelection2 True
7391     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
7392     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
7393     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7395     doc.ClearSelection2 True
7396     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
7397     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
7398     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7399     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
    Dim tangentTry As Long
    Dim tangentAlign As Long
    Dim tangentLog As String
    Dim tangentText As String
    Dim tangentOk As Boolean
7410     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7413     doc.ClearSelection2 True
7414     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7415     Set feature = InsertComponent("P01a", "P01a", transform, True)
7416     Remember "0", feature
7417     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7420     doc.ClearSelection2 True
7421     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7422     Set feature = InsertComponent("P16a", "P16a", transform, False)
7423     Remember "1", feature
7424     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7427     doc.ClearSelection2 True
7428     tangentTry = 0
7429     tangentAlign = 1
7430     tangentLog = ""
7431     Do
    stepLabel = currentIdentity & ": ClearSelection2"
7433         doc.ClearSelection2 True
7434         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
7435         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7436         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
7437         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentOk)
7438         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
7439         If tangentOk Then Exit Do
7440         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
7441         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
7443         doc.EditUndo2 1
7444         tangentAlign = 1 - tangentAlign
7445         tangentTry = tangentTry + 1
    Loop
7447     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
7448     Remember "2", feature
End Sub

Private Sub Build88()
    Dim feature As Object
    Dim transform As Variant
    Dim tangentTry As Long
    Dim tangentAlign As Long
    Dim tangentLog As String
    Dim tangentText As String
    Dim tangentOk As Boolean
7459     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7462     doc.ClearSelection2 True
7463     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7464     Set feature = InsertComponent("P01a", "P01a", transform, True)
7465     Remember "0", feature
7466     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7469     doc.ClearSelection2 True
7470     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7471     Set feature = InsertComponent("P16a", "P16a", transform, False)
7472     Remember "1", feature
7473     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7476     doc.ClearSelection2 True
7477     tangentTry = 0
7478     tangentAlign = 0
7479     tangentLog = ""
7480     Do
    stepLabel = currentIdentity & ": ClearSelection2"
7482         doc.ClearSelection2 True
7483         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
7484         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7485         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
7486         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentOk)
7487         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
7488         If tangentOk Then Exit Do
7489         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
7490         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
7492         doc.EditUndo2 1
7493         tangentAlign = 1 - tangentAlign
7494         tangentTry = tangentTry + 1
    Loop
7496     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
7497     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
7506     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7509     doc.ClearSelection2 True
7510     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7511     Set feature = InsertComponent("P01a", "block", transform, True)
7512     Remember "0", feature
7513     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7516     doc.ClearSelection2 True
7517     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7518     Set feature = InsertComponent("P02a", "ring", transform, False)
7519     Remember "1", feature
7520     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
7521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7523     doc.ClearSelection2 True
7524     Set axis1 = WorldAxis(1, 0, 0)
7525     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7527     doc.ClearSelection2 True
7528     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
7530     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
7532     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
7534     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7536     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7538     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7540     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
7541     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
7550     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7553     doc.ClearSelection2 True
7554     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7555     Set feature = InsertComponent("P01a", "block", transform, True)
7556     Remember "0", feature
7557     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7558     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7560     doc.ClearSelection2 True
7561     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7562     Set feature = InsertComponent("P02a", "ring", transform, False)
7563     Remember "1", feature
7564     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
7565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7567     doc.ClearSelection2 True
7568     Set axis1 = WorldAxis(1, 0, 0)
7569     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7571     doc.ClearSelection2 True
7572     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
7574     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
7576     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
7578     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7580     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7582     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7584     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
7585     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
7591     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7594     doc.ClearSelection2 True
7595     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7596     Set feature = InsertComponent("P01a", "block", transform, True)
7597     Remember "0", feature
7598     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7601     doc.ClearSelection2 True
7602     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7603     Set feature = InsertComponent("P02a", "ring", transform, False)
7604     Remember "1", feature
7605     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
7606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7608     doc.ClearSelection2 True
7609     AddConfigurationState "second", Array("ring"), "master"
7610     Set feature = lastFeature
7611     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
7617     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7620     doc.ClearSelection2 True
7621     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7622     Set feature = InsertComponent("P01a", "block", transform, True)
7623     Remember "0", feature
7624     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7627     doc.ClearSelection2 True
7628     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7629     Set feature = InsertComponent("P02a", "ring", transform, False)
7630     Remember "1", feature
7631     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
7632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7634     doc.ClearSelection2 True
7635     AddConfigurationState "second", Array("ring"), "second"
7636     Set feature = lastFeature
7637     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
7643     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7646     doc.ClearSelection2 True
7647     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7648     Set feature = InsertComponent("P01a", "block", transform, True)
7649     Remember "0", feature
7650     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7653     doc.ClearSelection2 True
7654     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7655     Set feature = InsertComponent("P02a", "ring", transform, False)
7656     Remember "1", feature
7657     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
7658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7660     doc.ClearSelection2 True
7661     AddDisplayStateState "View1", Array("ring"), "Default"
7662     Set feature = lastFeature
7663     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
7669     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7672     doc.ClearSelection2 True
7673     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7674     Set feature = InsertComponent("P01a", "block", transform, True)
7675     Remember "0", feature
7676     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7679     doc.ClearSelection2 True
7680     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7681     Set feature = InsertComponent("P02a", "ring", transform, False)
7682     Remember "1", feature
7683     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
7684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7686     doc.ClearSelection2 True
7687     AddDisplayStateState "View1", Array("ring"), "View1"
7688     Set feature = lastFeature
7689     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
7696     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7699     doc.ClearSelection2 True
7700     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7701     Set feature = InsertComponent("P01a", "block", transform, True)
7702     Remember "0", feature
7703     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7706     doc.ClearSelection2 True
7707     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7708     Set feature = InsertComponent("P02a", "ring", transform, False)
7709     Remember "1", feature
7710     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
7711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7713     doc.ClearSelection2 True
7714     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7716     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7718     doc.GraphicsRedraw2
7719     Set feature = lastFeature
7720     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
7727     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7728     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7730     doc.ClearSelection2 True
7731     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7732     Set feature = InsertComponent("P01a", "block", transform, True)
7733     Remember "0", feature
7734     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7737     doc.ClearSelection2 True
7738     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7739     Set feature = InsertComponent("P02a", "ring", transform, False)
7740     Remember "1", feature
7741     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
7742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7744     doc.ClearSelection2 True
7745     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7747     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7749     doc.GraphicsRedraw2
7750     Set feature = lastFeature
7751     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7760     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7763     doc.ClearSelection2 True
7764     StartSketch "XZ", Nothing, 0.0#
7765     p = LocalPoint(0.0#, 0.0#, 0.0#)
7766     q = LocalPoint(0.04#, 0.0#, 0.0#)
7767     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7768     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7770     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7771     EndEntity
7772     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7774     segment.ConstructionGeometry = False
7775     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7776     p = LocalPoint(0.04#, 0.0#, 0.0#)
7777     q = LocalPoint(0.04#, 0.0#, 0.005#)
7778     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7779     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7781     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7782     EndEntity
7783     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7785     segment.ConstructionGeometry = False
7786     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7787     p = LocalPoint(0.04#, 0.0#, 0.005#)
7788     q = LocalPoint(0.005#, 0.0#, 0.005#)
7789     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7790     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7792     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7793     EndEntity
7794     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7796     segment.ConstructionGeometry = False
7797     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7798     p = LocalPoint(0.005#, 0.0#, 0.005#)
7799     q = LocalPoint(0.005#, 0.0#, 0.03#)
7800     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7801     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7803     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7804     EndEntity
7805     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7807     segment.ConstructionGeometry = False
7808     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7809     p = LocalPoint(0.005#, 0.0#, 0.03#)
7810     q = LocalPoint(0.0#, 0.0#, 0.03#)
7811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7812     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7814     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7815     EndEntity
7816     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7818     segment.ConstructionGeometry = False
7819     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7820     p = LocalPoint(0.0#, 0.0#, 0.03#)
7821     q = LocalPoint(0.0#, 0.0#, 0.0#)
7822     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7823     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7825     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7826     EndEntity
7827     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7829     segment.ConstructionGeometry = False
7830     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7832     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7834     doc.SketchManager.InsertSketch True
7835     Set feature = NewestFeature()
7836     Remember "0", feature
7837     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7840     doc.ClearSelection2 True
7841     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7843     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7845     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7846     Remember "1", feature
7847     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7850     doc.ClearSelection2 True
7851     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
7852     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7854     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7855     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
