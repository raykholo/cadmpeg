Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.7 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.7"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Documents\\FixtureBuilder (created if missing). No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
' Metres: how far from the plane a tangent component's box may start (outside) or end (inside).
Private Const SIDE_TOL As Double = 0.00005
' Seconds a recipe may have used for a probe (a candidate after the first success) to still start.
Private Const PROBE_SECONDS As Long = 120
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
Private Const swHemPositionTypeInside As Long = 0
Private Const swBreakCornerTypeFillet As Long = 0
Private Const swCornerReliefError_InvalidBody As Long = 2
Private Const swMateDISTANCE As Long = 5
Private Const swAddMateError_ErrorUknown As Long = 0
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
Private Const swDocPART As Long = 1
Private Const swViewEntityType_Edge As Long = 1
Private Const swDxfVersion As Long = 0
Private Const swDxfFormat_R2000 As Long = 3
Private Const swHelixDefinedBy_PitchAndRevolution As Long = 0
Private Const swHelixDefinedBy_HeightAndRevolution As Long = 1
Private Const swHelixDefinedBy_HeightAndPitch As Long = 2
Private Const swHelixDefinedBy_Spiral As Long = 3
Private Const swRefPlaneReferenceConstraint_Perpendicular As Long = 2
Private Const swRefPlaneReferenceConstraint_Coincident As Long = 4
Private app As Object
Private doc As Object
Private refs As Object
Private lastFeature As Object
Private root As String
Private currentFolder As String
Private components As Object
Private baseRoute As String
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
Private variableFilletDead As String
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
Private pickView As Object
Private drawingInterface As Object
Private dimensionValue As Object
' Round 9 probe mode: the candidate approach the feature functions use now ("" outside a candidate recipe, which means the first one),
' the results.json "probes" array and "probe_kept" value of the recipe in progress, the note a candidate left, the files and the
' ShowFeatureErrorDialog state of the attempt in progress.
Private probeCandidate As String
Private probesJson As String
Private probeKept As String
Private probeNote As String
Private attemptFiles As String
Private attemptOldErrors As Boolean
Private attemptErrorsSaved As Boolean

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long, attempt As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
132     On Error GoTo Fatal
133     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
135     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
137     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
138     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
140     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
142     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
143     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
145     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
147     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
148     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
150     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
152     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
153     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
155     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
157     revision = app.RevisionNumber()
158     pieces = Split(revision, ".")
159     swMajor = CLng(pieces(0))
160     version = CStr(CLng(pieces(0)) + 1992)
161     build = "0"
162     If UBound(pieces) > 0 Then
163         build = pieces(1)
164         For i = 2 To UBound(pieces)
165             build = build & "-" & pieces(i)
        Next i
    End If
168     target = OUTPUT_FOLDER
169     Set fs = CreateObject("Scripting.FileSystemObject")
170     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
173         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
175         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
178     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
180     folder = fs.BuildPath(target, root)
181     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
183     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
184         attempt = attempt + 1
185         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
187         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
190     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
192     oldStep = app.GetUserPreferenceIntegerValue(78)
193     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
195     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
196     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
198     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
199     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
200     For i = 0 To 107 - 1
201         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
203     Set shellApp = CreateObject("WScript.Shell")
204     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
208     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
209     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
210     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
213     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
214     On Error Resume Next
215     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
216     Resume Cleanup
Cleanup:
218     On Error Resume Next
219     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
221     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
222     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
223     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
225     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
226     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
227     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
229     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
230     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
231     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
233     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
234     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
235     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
237     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
238     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
239     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
248     On Error GoTo Failed
249     Set doc = Nothing
250     Set loadedDocs = Nothing
251     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
252     attemptErrorsSaved = False
253     started = Timer
254     identity = DesignId(index)
255     currentIdentity = identity
256     Set mitigations = CreateObject("Scripting.Dictionary")
257     Set primaryFailures = CreateObject("Scripting.Dictionary")
258     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
259     matrixLogged = False
260     drivenCount = 0
261     Set widthDimension = Nothing
262     apiInputs = "": callInputs = ""
263     stepLabel = identity & ": preflight"
264     status = "failed"
265     files = "[]"
266     currentFolder = folder
267     message = Unsupported(index)
268     If Len(message) = 0 Then message = MissingDependency(index, folder)
269     If Len(message) = 0 Then message = VersionGate(index, major)
270     If major < 26 Then message = "needs SolidWorks 2018+"
271     If Len(message) > 0 Then
272         status = "not_scripted"
273         GoTo Finished
    End If
275     If CandidateCount(index) = 0 Then
276         AttemptDesign index, folder, True
277         status = "ok"
278         files = attemptFiles
    Else
280         RunProbes index, folder, started, status, message, files
    End If
282     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
285     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
286     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
287     status = "failed"
288     files = "[]"
289     Resume Finished
Finished:
291     On Error GoTo ReportFailed
292     priorRows = resultRows
293     If Len(priorRows) > 0 Then priorRows = priorRows & ","
294     GoSub PersistRow
295     On Error GoTo CleanupFailed
296     EndEntity
297     If status <> "ok" Then
298         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
300         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
302         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
304         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
306         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
308         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
310     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
312         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
314         app.CloseDoc doc.GetTitle()
    End If
316     Set doc = Nothing
317     If Not loadedDocs Is Nothing Then
318         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
320             app.CloseDoc CStr(title)
        Next title
    End If
323     Set loadedDocs = Nothing
324     On Error GoTo ReportFailed
325     GoSub PersistRow
326     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
327     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
330     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
331     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
332     status = "failed"
333     files = "[]"
334     GoSub PersistRow
335     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
338     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
340     elapsed = Timer - started
341     If elapsed < 0 Then elapsed = elapsed + 86400#
342     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
346     If CandidateCount(index) > 0 And status <> "not_scripted" Then
347         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
349     resultRow = resultRow & "}"
350     resultRows = priorRows & resultRow
351     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
352     Return
End Sub

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
360     identity = currentIdentity
361     matrixLogged = False
362     drivenCount = 0
363     Set widthDimension = Nothing
364     probeNote = ""
365     Set refs = CreateObject("Scripting.Dictionary")
366     Set components = CreateObject("Scripting.Dictionary")
367     Set stateChecks = New Collection
368     Set loadedDocs = New Collection
369     Set lastFeature = Nothing
370     If IsDrawing(index) Then
371         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
373         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
375         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
376         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
377         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
379         loadedDocs.Add model.GetTitle()
    Else
381         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
384     Set doc = app.NewDocument(template, 0, 0#, 0#)
385     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
387     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
389     attemptOldErrors = doc.ShowFeatureErrorDialog
390     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
392     doc.ShowFeatureErrorDialog = False
393     BuildDesign index
394     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
396         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
398     VerifyEquations
399     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
400     Set fs = CreateObject("Scripting.FileSystemObject")
401     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
402     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
403     attemptFiles = "[]"
404     If Not saveResult Then Exit Sub
405     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
407     SaveFile fs.BuildPath(folder, native)
408     If IsDrawing(index) Then
409         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
411         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
413         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
415         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
418     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
420         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
422         app.CloseDoc doc.GetTitle()
423         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
425         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
427     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
433     On Error GoTo Failed
434     AttemptDesign index, folder, saveResult
435     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
438     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
439     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
445     On Error GoTo Failed
446     If doc Is Nothing Then entityModeSaved = False
447     EndEntity
448     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
450         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
452         app.CloseDoc doc.GetTitle()
    End If
454     Set doc = Nothing
455     attemptErrorsSaved = False
456     If Not loadedDocs Is Nothing Then
457         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
459             app.CloseDoc CStr(title)
        Next title
    End If
462     Set loadedDocs = Nothing
463     Exit Sub
Failed:
465     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
466     Set doc = Nothing
467     Set loadedDocs = Nothing
468     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
473     Set fs = CreateObject("Scripting.FileSystemObject")
474     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
476         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
482     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
483     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
484     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
493     count = CandidateCount(index)
494     probesJson = ""
495     probeKept = ""
496     status = "failed"
497     For k = 1 To count
498         itemName = CandidateName(index, k)
499         elapsed = Timer - started
500         If elapsed < 0 Then elapsed = elapsed + 86400#
501         If kept And elapsed > PROBE_SECONDS Then
502             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
503             entry = ProbeEntry(itemName, False, failure, "")
504             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        Else
506             probeCandidate = itemName
507             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
509                 Set mitigations = CreateObject("Scripting.Dictionary")
510                 Set primaryFailures = CreateObject("Scripting.Dictionary")
511                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
513             failure = TryAttempt(index, folder, Not kept)
514             ReleaseAttempt folder
515             probeCandidate = ""
516             If Len(failure) = 0 Then
517                 entry = ProbeEntry(itemName, True, "", probeNote)
518                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
519                 If Not kept Then
520                     kept = True
521                     probeKept = Left$(itemName, 60)
522                     files = attemptFiles
523                     Set keptMitigations = mitigations
524                     Set keptPrimary = primaryFailures
525                     Set keptFallback = fallbackSuccesses
                End If
            Else
528                 entry = ProbeEntry(itemName, False, failure, "")
529                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
530                 If Len(summary) > 0 Then summary = summary & " | "
531                 summary = summary & itemName & ": " & failure
532                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
535         If k <= 20 Then
536             If Len(probesJson) > 0 Then probesJson = probesJson & ","
537             probesJson = probesJson & entry
        End If
    Next k
540     If kept Then
541         status = "ok"
542         Set mitigations = keptMitigations
543         Set primaryFailures = keptPrimary
544         Set fallbackSuccesses = keptFallback
    Else
546         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
553     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
554     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
559     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
561     TryTopologySelect = topology.Select4(appendSelection, data)
562     Exit Function
Failed:
564     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
569     If swMajor < 34 And Not always Then Exit Sub
570     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
571     mitigations(itemName) = mitigations(itemName) + 1
572     If primaryFailed Then
573         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
574         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
575         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
581     For Each itemName In mitigations.Keys
582         If Len(entries) > 0 Then entries = entries & " "
583         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
584         If primaryFailures.Exists(itemName) Then
585             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
588     If Len(entries) = 0 Then entries = "none"
589     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
594     For Each itemName In mitigations.Keys
595         If Len(entries) > 0 Then entries = entries & ","
596         counts = "{""count"":" & CStr(mitigations(itemName))
597         If primaryFailures.Exists(itemName) Then
598             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
600         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
602     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
607     channel = FreeFile
608     Open folder & "\FixtureBuilder.log" For Append As #channel
609     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
612     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
617     Set fs = CreateObject("Scripting.FileSystemObject")
618     If Len(tried) > 0 Then tried = tried & "; "
619     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
621     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
628     Set fs = CreateObject("Scripting.FileSystemObject")
629     Select Case kind
        Case "part"
631             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
633             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
635             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
637     If Len(override) > 0 Then
638         candidate = TryTemplate(override, tried)
639         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
642     defaultTemplate = app.GetUserPreferenceStringValue(preference)
643     If Len(defaultTemplate) > 0 Then
644         candidate = TryTemplate(defaultTemplate, tried)
645         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
648     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
650     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
652     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
654     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
656     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
658     extension = fs.GetExtensionName(filename)
659     For Each folder In Split(folders, ";")
660         folder = Trim$(CStr(folder))
661         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
663             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
664             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
666             match = fs.BuildPath(folder, "*." & extension)
667             If Len(tried) > 0 Then tried = tried & "; "
668             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
670             If fs.FolderExists(folder) Then
671                 match = Dir$(match)
672                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
674                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
675                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
676                     match = Dir$()
                Loop
            End If
        End If
    Next folder
681     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
685     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
691     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
692     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
698     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
700     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
702     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
704     Set manager = doc.Extension.CustomPropertyManager("")
705     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
707         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
709         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
712     configs = doc.GetConfigurationNames()
713     If Not IsEmpty(configs) Then
714         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
716             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
717             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
719                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
721                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
729     text = Replace(text, "\", "\\")
730     text = Replace(text, Chr$(34), "\" & Chr$(34))
731     text = Replace(text, vbCr, "\r")
732     text = Replace(text, vbLf, "\n")
733     text = Replace(text, vbTab, "\t")
734     For code = 0 To 31
735         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
737     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
742     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
743     Set regex = CreateObject("VBScript.RegExp")
744     regex.Global = True
745     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
746     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
751     Set stream = CreateObject("ADODB.Stream")
752     stream.Type = 2
753     stream.Charset = "utf-8"
754     stream.Open
755     stream.WriteText text
756     stream.Position = 0
757     stream.Type = 1
758     stream.Position = 3
759     Set binaryStream = CreateObject("ADODB.Stream")
760     binaryStream.Type = 1
761     binaryStream.Open
762     stream.CopyTo binaryStream
763     binaryStream.SaveToFile path, 2
764     binaryStream.Close
765     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
769     If itemName = "last" Then
770         Set Ref = lastFeature
    Else
772         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
777     Require feature, "Feature API returned no feature"
778     Set lastFeature = feature
779     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
781     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
785     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
789     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
795     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
797     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
799     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
802     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
804     If TypeOf entity Is SldWorks.SketchSegment Then
805         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
807         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
809         Set topology = entity
810         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
814             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
815             selected = TryTopologySelect(topology, appendSelection, data)
816             afterSelect = before
817             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
819                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
820                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
821                 If Select4Grew(appendSelection, before, afterSelect) Then
822                     RecordMitigation "select4-false-but-selected", True
823                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
824                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
829             selected = topology.Select4(appendSelection, data)
        End If
831         If Not selected Then
832             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
833             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
835             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
836                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
838             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
846     If appendSelection Then
847         Select4Grew = (after = before + 1)
    Else
849         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
858     If Not appendSelection Then Exit Function
859     RecordMitigation "multiselect2-append-count", True
860     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
861     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
862     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
863     If after <> before + 1 Then Exit Function
864     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
865     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
871     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
872     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
873     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
874     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
881     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
883     bodies = PartDocument(doc).GetBodies2(0, False)
884     If Not IsEmpty(bodies) Then
885         For Each body In bodies
886             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
888                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
891                 entities = body.GetEdges()
            End If
893             If Not IsEmpty(entities) Then
894                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
896                     closeFlag = entity.GetClosestPointOn(x, y, z)
897                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
898                     matches = False
899                     If distance <= 0.0000001 ^ 2 Then
900                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
902                             normal = entity.Normal
903                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
906                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
908                             tangent = curve.Evaluate2(closeFlag(3), 1)
909                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
910                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
913                     If matches Then
914                         count = count + 1
915                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
921     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
927     doc.ClearSelection2 True
928     If Not face Is Nothing Then
929         sketchPlane = "face"
930         Pick face, False, 0
    Else
932         sketchPlane = plane
933         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
935         Set feature = doc.FirstFeature()
936         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
938             If feature.GetTypeName2() = "RefPlane" Then
939                 If count = wanted Then Exit Do
940                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
943             Set feature = feature.GetNextFeature()
        Loop
945         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
947         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
948         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
950             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
951             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
953             doc.ClearSelection2 True
954             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
956             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
960     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
962     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
967     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
969     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
970     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
971     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
973     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
975     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
976     Require active, "Assembly activation failed"
977     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
979     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
980     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
982     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
983     Set components(itemName) = component
984     Ground component, grounded
985     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
990     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
992     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
993     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
995         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
998         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1004     Set assemblyDoc = doc
1005     On Error GoTo Failed
1006     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1008     Set doc = component.GetModelDoc2()
1009     Require doc, "Component model is not loaded"
1010     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1011     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1013     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1014     Require ComponentGeom, "Component entity mapping failed"
1015     Exit Function
Failed:
1017     message = "(line " & CStr(Erl) & "): " & Err.Description
1018     Set doc = assemblyDoc
1019     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1027     If Left$(probeCandidate, 4) <> "face" Then
1028         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1029         Exit Function
    End If
1031     Set assemblyDoc = doc
1032     On Error GoTo Failed
1033     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1035     Set doc = component.GetModelDoc2()
1036     Require doc, "Component model is not loaded"
1037     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1038     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1040     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1042     faces = edge.GetTwoAdjacentFaces2()
1043     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1044     For i = LBound(faces) To UBound(faces)
1045         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1047         normal = face.Normal
1048         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1050         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1051             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1052             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1054                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1055                 Exit For
            End If
        End If
    Next i
1059     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1060     Exit Function
Failed:
1062     message = "(line " & CStr(Erl) & "): " & Err.Description
1063     Set doc = assemblyDoc
1064     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1069     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1073     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1079     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1080     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1084         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1086         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1087         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1088         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1089         upper = 0#
1090         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1092         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1093         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1096     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1097     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1107     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1109     bodies = PartDocument(doc).GetBodies2(0, False)
1110     If Not IsEmpty(bodies) Then
1111         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1113             entities = body.GetFaces()
1114             If Not IsEmpty(entities) Then
1115                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1117                     closeFlag = entity.GetClosestPointOn(x, y, z)
1118                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1120                         Set surface = entity.GetSurface()
1121                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1123                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1125                                 params = surface.CylinderParams
1126                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1127                                 If length > 0 Then
1128                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1129                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1130                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1131                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1132                                     If size > 0.000000001 Then
1133                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1134                                             count = count + 1
1135                                             Set CylinderFace = entity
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
1146     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1151     Set assemblyDoc = doc
1152     On Error GoTo Failed
1153     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1155     Set doc = component.GetModelDoc2()
1156     Require doc, "Component model is not loaded"
1157     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1158     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1160     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1161     Require ComponentCylinderGeom, "Component entity mapping failed"
1162     Exit Function
Failed:
1164     message = "(line " & CStr(Erl) & "): " & Err.Description
1165     Set doc = assemblyDoc
1166     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1175     box = component.GetBox(False, False)
1176     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1177     If nx <> 0 Then
1178         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1180         index = 1: sign = ny: plane = py
    Else
1182         index = 2: sign = nz: plane = pz
    End If
1184     a = sign * (box(index) - plane)
1185     b = sign * (box(index + 3) - plane)
1186     low = a: high = b
1187     If b < a Then
1188         low = b: high = a
    End If
1190     centre = (low + high) / 2
1191     If wantOutside Then
1192         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1194         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1196     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1203     Set surface = entity.GetSurface()
1204     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1206     params = surface.CylinderParams
1207     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1208     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1213     For Each item In values
1214         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1220     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1222     For Each key In components.Keys
1223         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1225         map(CStr(key)) = CStr(component.Name2)
    Next key
1227     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1238     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1239         RecordMitigation "showconfiguration-already-active", False, True
1240         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1243     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1245     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1246     If nowActive = configName Then
1247         If Not shown Then
1248             RecordMitigation "showconfiguration-false-but-active", True, True
1249             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1251         Exit Sub
    End If
1253     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1262     Set configManager = doc.ConfigurationManager
1263     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1265     existing = doc.GetConfigurationNames()
1266     If Not IsEmpty(existing) Then
1267         For Each item In existing
1268             If Len(names) > 0 Then names = names & ", "
1269             names = names & CStr(item)
1270             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1274     Set config = configManager.ActiveConfiguration
1275     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1277     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1280     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1281     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1283     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1285     If config.Name <> configName Then
1286         RecordMitigation "configuration-activate-after-add", True, True
1287         ActivateConfiguration doc, configName, "the new configuration"
1288         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1290     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1293         instance = CStr(components(CStr(item)).Name2)
1294         statuses = ""
1295         For attempt = 0 To 1
1296             If attempt = 1 Then
1297                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1299                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1302             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1304             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1305             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1306             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1308             status = component.SetSuppression2(0)
1309             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1310             If status = swSuppressionChangeOk Then
1311                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1312                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1313                 Exit For
            End If
        Next attempt
1316         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1318     wanted = master
1319     If requestedActive <> "master" Then wanted = configName
1320     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1322     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1324     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1325     Set entry = CreateObject("Scripting.Dictionary")
1326     entry("kind") = "configuration"
1327     entry("master") = master
1328     entry("name") = configName
1329     entry("active") = wanted
1330     entry("targets") = targets
1331     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1333     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1341     Set configManager = doc.ConfigurationManager
1342     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1344     Set config = configManager.ActiveConfiguration
1345     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1347     states = config.GetDisplayStates()
1348     If Not IsEmpty(states) Then
1349         For Each item In states
1350             If Len(names) > 0 Then names = names & ", "
1351             names = names & CStr(item)
1352             defaultState = CStr(item)
1353             count = count + 1
        Next item
    End If
1356     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1357     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1359     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1361     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1362     For Each item In targets
1363         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1365         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1367         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1369             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1371             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1373             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1374             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1377     wanted = defaultState
1378     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1380     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1381     Set entry = CreateObject("Scripting.Dictionary")
1382     entry("kind") = "display_state"
1383     entry("default") = defaultState
1384     entry("name") = stateName
1385     entry("active") = wanted
1386     entry("targets") = targets
1387     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1389     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1394     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1396     everyComponent = AssemblyDocument(model).GetComponents(True)
1397     If Not IsEmpty(everyComponent) Then
1398         For Each item In everyComponent
1399             Set component = item
    stepLabel = currentIdentity & ": Name2"
1401             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1404     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1412     existing = model.GetConfigurationNames()
1413     For Each item In existing
1414         If Len(names) > 0 Then names = names & ", "
1415         names = names & CStr(item)
1416         count = count + 1
1417         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1419     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1421     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1423     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1425     active = config.Name
1426     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1427     Set instanceMap = entry("components")
1428     For Each item In existing
1429         ActivateConfiguration model, CStr(item), "saved configuration"
1430         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1432         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1434             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1435             Set component = parts(CStr(instanceMap(label)))
1436             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1438             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1441     ActivateConfiguration model, active, "saved configuration (reactivating)"
1442     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1447     Set parts = SavedComponents(model)
1448     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1450     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1452         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1453         Set component = parts(CStr(instanceMap(label)))
1454         expected = swComponentVisible
1455         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1457         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1465     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1467     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1469     states = config.GetDisplayStates()
1470     For Each item In states
1471         If Len(names) > 0 Then names = names & ", "
1472         names = names & CStr(item)
1473         count = count + 1
1474         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1476     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1478     CheckVisibility model, entry, CStr(entry("active"))
1479     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1481         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1482         CheckVisibility model, entry, CStr(item)
    Next item
1484     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1491     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1492     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1493     Require model, "The saved assembly could not be reopened to read its states back"
1494     On Error GoTo Failed
1495     For Each entry In stateChecks
1496         If Len(report) > 0 Then report = report & "; "
1497         If CStr(entry("kind")) = "configuration" Then
1498             report = report & ReadBackConfiguration(model, entry)
        Else
1500             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1504     app.CloseDoc model.GetTitle()
1505     CheckSavedStates = "saved file read back: " & report
1506     Exit Function
Failed:
1508     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1510     app.CloseDoc model.GetTitle()
1511     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1516     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1518     Set feature = doc.FirstFeature()
1519     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1521         If feature.GetTypeName2() = "RefPlane" Then
1522             If count = wanted Then Exit Do
1523             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1526         Set feature = feature.GetNextFeature()
    Loop
1528     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1530     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1532     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1533     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1535         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1536         Require feature, "Reference plane failed"
1537         Set feature = NewestFeature()
    End If
1539     Require feature, "Reference plane failed"
1540     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1546     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1548     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1550     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1551     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1553     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1555     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1557     doc.ClearSelection2 True
1558     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1560     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1561     Set WorldAxis = NewestFeature()
1562     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1568     Set vertex = edge.GetStartVertex()
1569     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1571     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1573     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1574     For i = 0 To 1
1575         Set vertex = vertices(i)
1576         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1578         point = vertex.GetPoint()
1579         If PointDistance(point, startPoint) <= 0.0000001 Then
1580             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1582             radii(i) = endRadius
        Else
1584             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1587     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1588     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1592     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1598     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1599     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1601     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1606     ReDim result(LBound(values) To UBound(values))
1607     For i = LBound(values) To UBound(values)
1608         result(i) = CDbl(values(i))
    Next i
1610     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1615     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1617     Set point = app.GetMathUtility().CreatePoint(coordinates)
1618     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1620     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1622     Set point = point.MultiplyTransform(sketchTransform)
1623     Require point, "Math point transform failed"
1624     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1627         values = point.ArrayData
1628         RecordMitigation "arraydata-copy-always"
1629         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1630             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1632             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1636         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1647     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1648     matrix = TransformValues(sketchTransform)
1649     If Not MatrixUsable(matrix) Then Exit Function
1650     localValues = MatrixPoint(matrix, x, y, z)
1651     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1652     RecordMitigation "localpoint-arraydata-mismatch"
1653     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1656     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1665     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1666     If planar Then
1667         mapped = PlaneMap(x, y, z)
1668         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1669             RecoverLocalPoint = mapped
1670             Exit Function
        End If
    End If
1673     RecordMitigation "localpoint-zero-detected"
1674     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1675     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1676     If Not matrixLogged Then
1677         If IsArray(matrix) Then
1678             note = note & " matrix=" & NumberList(matrix)
        Else
1680             note = note & " matrix=unavailable"
        End If
1682         matrixLogged = True
    End If
1684     If MatrixUsable(matrix) Then
1685         localValues = MatrixPoint(matrix, x, y, z)
1686         If planar Then
1687             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1688                 RecordMitigation "localpoint-matrix-mismatch"
1689                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1690                 localValues = Empty
            End If
        End If
1693         If IsArray(localValues) Then
1694             RecordMitigation "localpoint-matrix"
1695             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1696             RecoverLocalPoint = localValues
1697             Exit Function
        End If
    End If
1700     If planar Then
1701         RecordMitigation "localpoint-planemap"
1702         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1703         RecoverLocalPoint = mapped
1704         Exit Function
    End If
1706     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1707     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1713     On Error GoTo Failed
1714     TransformValues = sketchTransform.ArrayData
1715     Exit Function
Failed:
1717     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1723     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1733     If Not IsArray(matrix) Then Exit Function
1734     first = LBound(matrix)
1735     If UBound(matrix) - first < 12 Then Exit Function
1736     For i = 0 To 12
1737         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1739     For i = 0 To 2
1740         For j = 0 To 2
1741             dot = 0#
1742             For k = 0 To 2
1743                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1745             expected = 0#
1746             If i = j Then expected = 1#
1747             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1750     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1756     first = LBound(matrix)
1757     scaleFactor = CDbl(matrix(first + 12))
1758     For j = 0 To 2
1759         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1761     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1766     For i = LBound(values) To UBound(values)
1767         If i > LBound(values) Then text = text & ","
1768         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1770     NumberList = text
End Function

Private Sub BeginEntity()
1774     If swMajor < 34 Then Exit Sub
1775     oldAddToDB = doc.SketchManager.AddToDB
1776     entityModeSaved = True
1777     doc.SketchManager.AddToDB = True
1778     RecordMitigation "addtodb-always"
1779     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1783     If Not entityModeSaved Then Exit Sub
1784     doc.SketchManager.AddToDB = oldAddToDB
1785     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1791     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1793     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1795     Set display = doc.AddDimension2(x, y, z)
1796     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1798     Set value = display.GetDimension2(0)
1799     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1801     value.SystemValue = size
1802     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1809     Set equations = doc.GetEquationMgr()
1810     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1812     index = equations.Add2(equations.GetCount(), text, True)
1813     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1819     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1821     text = """" & target.FullName & """ = " & rightSide
1822     AddEquation text
1823     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1824     Set drivenDimensions(drivenCount) = target
1825     drivenExpected(drivenCount) = expected
1826     drivenLabels(drivenCount) = label & ": " & text
1827     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1832     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1834         measured = drivenDimensions(i).SystemValue
1835         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1843     Set feature = doc.FeatureByPositionReverse(0)
1844     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1846         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1848     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1854     Set feature = doc.FirstFeature()
1855     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1857         If feature.GetTypeName2() = wanted Then
1858             Set FindFeature = feature
1859             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1862         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1868     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1869     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1875     bodies = SolidBodies()
1876     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1878         properties = body.GetMassProperties(1#)
1879         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1881     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1888     direction(axisIndex) = side
1889     bodies = SolidBodies()
1890     first = True
1891     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1893         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1894         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1899         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1900         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1906     measured = MeasuredVolume()
1907     tolerance = 0.0001 * Abs(expected)
1908     If tolerance < 0.05 Then tolerance = 0.05
1909     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1910     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1915     measured = MeasuredExtreme(axisIndex, side)
1916     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1917     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1918     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1923     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1924     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1925     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1930     Set feature = FindFeature("SheetMetal")
1931     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1933     Set sheetData = feature.GetDefinition()
1934     Require sheetData, "Sheet-Metal feature data unavailable"
1935     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1940             Set allowance = sheetData.GetCustomBendAllowance()
1941             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1943             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1945             measured = allowance.KFactor
    End Select
1947     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1948     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1952     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1953     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1959     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1961         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1962         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1964         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1966         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1971     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1972     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1982     baseRoute = ""
1983     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1984     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1985     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1987     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1988     If Not feature Is Nothing Then
1989         baseRoute = "insert"
1990         Set BaseFlangeFeature = feature
1991         Exit Function
    End If
1993     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1997     RecordMitigation "baseflange-doc-example", True, True
1998     PrepareBaseFlange profileFeature, kFactor, False
1999     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2001     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2002     If Not feature Is Nothing Then
2003         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2005         Set sheet = FindFeature("SheetMetal")
2006         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2008         Set sheetData = sheet.GetDefinition()
2009         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2011         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2013         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2015         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2017         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2019         sheetData.ReleaseSelectionAccess
2020         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2021         baseRoute = "insert"
2022         Set BaseFlangeFeature = feature
2023         Exit Function
    End If
2025     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2027     RecordMitigation "baseflange-featuredata", True, True
2028     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2029     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2031     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2032     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2034     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2036     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2039     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2041         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2043         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2046         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2049     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2051     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2053     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2055     Set feature = doc.FeatureManager.CreateFeature(baseData)
2056     If Not feature Is Nothing Then
2057         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2058         baseRoute = "featuredata"
2059         Set BaseFlangeFeature = feature
2060         Exit Function
    End If
2062     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2063     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2069     Set flange = FindFeature("SMBaseFlange")
2070     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2072     Set baseFlangeData = flange.GetDefinition()
2073     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2075     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2076     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2078         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2080         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2083         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2085         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2088     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2090     baseFlangeData.ReleaseSelectionAccess
2091     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2092     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2097     near = MeasuredExtreme(axisIndex, -side)
2098     far = MeasuredExtreme(axisIndex, side)
2099     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2100         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2102         BaseFlangeSide = "wrong"
    Else
2104         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2109     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2114     doc.EditUndo2 1
2115     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2124     Set profileFeature = lastFeature
2125     Require profileFeature, "Base flange profileFeature sketch missing"
2126     origin = planeOffset * 1000#
2127     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2129     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2130     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2131     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2132     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2134         RecordMitigation "baseflange-thicken-reverse", True, True
2135         BaseFlangeUndo
2136         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2137         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2138         If verdict = "ok" Then
2139             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2141             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2144             RecordMitigation "baseflange-reverse-direction", True, True
2145             BaseFlangeUndo
2146             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2147             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2148             If verdict = "ok" Then
2149                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2151                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2154                 RecordMitigation "baseflange-modify-reverse", True, True
2155                 BaseFlangeUndo
2156                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2157                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2158                 For Each member In Array("ReverseThickness", "ReverseDirection")
2159                     If verdict = "ok" Then Exit For
2160                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2161                     FlipBuiltBaseFlange CStr(member), tried
2162                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2163                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2164                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2165                         FlipBuiltBaseFlange CStr(member), tried
2166                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2169                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2170                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2174     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2175     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2184     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2186     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2187     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2189     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2191     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2193     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2195     Set profileSketch = doc.SketchManager.ActiveSketch
2196     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2198     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2199     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2200     If IsArray(spanStart) Then
2201         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2202         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2203         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2207         doc.ClearSelection2 True
2208         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2210         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2212         segments = profileSketch.GetSketchSegments()
2213         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2214         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2216         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2218         Set endPoint = profileLine.GetEndPoint2()
2219         Require startPoint, "Converted flange edge has no start point"
2220         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2222         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2224         pb = Array(endPoint.X, endPoint.Y, 0#)
2225         count = 4
    End If
2227     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2228     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2229     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2230     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2231     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2232     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2233     For i = 0 To count - 2
2234         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2235         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2237         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2238         EndEntity
2239         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2242     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2244     doc.SketchManager.InsertSketch True
2245     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2249     Set flangeEdges(0) = edge
2250     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2251     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2259     ReDim edges(count - 1)
2260     ReDim sketches(count - 1)
2261     For i = 0 To count - 1
2262         Set edges(i) = flangeEdges(i)
2263         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2266     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2267     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2268     edgeList = edges
2269     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2271     result = flangeData.AddEdges(edgeList, sketchList)
2272     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2274     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2276     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2278     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2280     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2282     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2284     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2286     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2288     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2290     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2292     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2293     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2295         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2297         flangeData.UseReliefRatio = (reliefMode = 1)
2298         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2300             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2303             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2305             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2309     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2310     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2312     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2313     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2315     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2316     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2317         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2319     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
2323     If reliefType = swCornerTearRelief Then Exit Sub
    stepLabel = currentIdentity & ": SlotLength"
2325     If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Object, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long, readback As String
2335     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2339     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2340     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2342     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2344     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2345     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2349         RecordMitigation "corner-relief-body-scope", True, True
2350         bodyList = SolidBodies()
2351         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2352         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2354         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2356         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2357         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2358         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2359         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2361         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2362         If reliefError = swCornerReliefError_InvalidBody Then
2363             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2365             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2366             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2368             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2370         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2372     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2373     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2374     For index = LBound(corners) To UBound(corners)
2375         Set cornerItem = corners(index)
2376         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2378             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2380             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2382             cornerItem.SlotWidth = sizeValue
        End If
    Next index
    ' Round 9 probe candidates for the read-back (field, 34.4.0: GetCornerAtIndex with a Variant holder died with Err 13, type mismatch):
    ' the holder declared As Object, the size read from the corner objects CollectAllCorners returned, or no read-back at all.
2387     readback = probeCandidate
2388     If Len(readback) = 0 Then readback = "getcorner-as-object"
2389     callInputs = callInputs & " readback=" & readback
2390     If readback = "getcorner-as-object" Then
2391         For index = 0 To UBound(corners) - LBound(corners)
2392             Set holder = Nothing
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2394             reliefError = cornerData.GetCornerAtIndex(index, holder)
2395             If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2396             Set cornerItem = holder
2397             CheckCornerSize cornerItem, index, reliefType, sizeValue
        Next index
    ElseIf readback = "collected-corners-readback" Then
2400         For index = LBound(corners) To UBound(corners)
2401             Set cornerItem = corners(index)
2402             CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
        Next index
    End If
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2406     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2407     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2408     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2418     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2420     b = edge.GetEndVertex().GetPoint()
2421     length = PointDistance(a, b)
2422     If kind = "width" Then
2423         If PointDistance(corner, b) < 0.000000001 Then
2424             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2426             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2428         startAt = firstValue: endAt = firstValue + secondValue
    Else
2430         k = 0
2431         For i = 1 To 2
2432             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2434         If b(k) < a(k) Then
2435             swap = a: a = b: b = swap
        End If
2437         startAt = firstValue: endAt = length - secondValue
    End If
2439     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2440     For i = 0 To 2
2441         unit(i) = (b(i) - a(i)) / length
2442         startPoint(i) = a(i) + unit(i) * startAt
2443         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2445     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2452     first = LBound(matrix)
2453     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2454     length = Sqr(du * du + dv * dv)
2455     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2456     nu = -dv / length: nv = du / length
2457     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2458     If component * side < 0 Then
2459         nu = -nu: nv = -nv: component = -component
    End If
2461     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2462     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The side of the hem is information, not a verdict: a hem rolls over the edge, so the + extreme along the hem axis rises
    ' by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse values). The one thing that does prove a wrong
    ' fold: a hem requested toward + the axis that left that extreme alone.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
2472     candidate = probeCandidate
2473     If Len(candidate) = 0 Then candidate = "reverse-false"
2474     reverseSide = (Right$(candidate, 12) = "reverse-true")
2475     before = MeasuredExtreme(hemAxis, 1)
2476     target(0) = x: target(1) = y: target(2) = z
2477     If Left$(candidate, 15) = "edge-other-face" Then
2478         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2481     doc.ClearSelection2 True
2482     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2483     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2485     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2486     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2488     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2489     after = MeasuredExtreme(hemAxis, 1)
2490     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-")
2491     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side (information): " & noteText & "; " & callInputs
2492     If hemSide > 0 And Not (after > before + 0.001) Then Err.Raise 5, , "Hem requested toward + the axis did not raise the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme (" & noteText & "): " & callInputs
2493     probeNote = noteText
2494     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2499     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2500     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2501         RecordMitigation "hem-edge-at-flange-top", False, True
2502         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2507     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2517     matrix = view.ModelToViewTransform.ArrayData
2518     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2519     first = LBound(matrix)
2520     For i = 0 To 5
2521         ones = 0
2522         zeros = 0
2523         For j = 0 To 2
2524             If i < 3 Then
2525                 value = CDbl(matrix(first + 3 * i + j))
            Else
2527                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2529             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2530             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2532         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2534     For i = 0 To 2
2535         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2542     first = LBound(matrix)
2543     For j = 0 To 2
2544         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2546     For i = 0 To 2
2547         For j = 0 To 2
2548             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2551     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2555     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2563     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2568     For i = 0 To 2
2569         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2571     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2577     stored = record(key)
2578     If convert = 0 Then
2579         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2581         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2592     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2594     matrix = view.ModelToViewTransform.ArrayData
2595     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2597     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2598     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2599     Set found = New Collection
2600     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2602         Set curve = entity.GetCurve()
2603         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2605             If curve.IsLine() Then
2606                 Set record = CreateObject("Scripting.Dictionary")
2607                 record("kind") = "line"
2608                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2610                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2612                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2614                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2617                 parameters = curve.CircleParams
2618                 Set record = CreateObject("Scripting.Dictionary")
2619                 record("kind") = "circle"
2620                 Set record("entity") = entity
2621                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2623                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2628     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2629     chosen = -1
2630     For convert = 0 To 1
2631         ok = True
2632         For Each record In found
2633             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2634             If record("kind") = "line" Then
2635                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2638         If ok Then
2639             chosen = convert
2640             Exit For
        End If
    Next convert
2643     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2644     spaceName = IIf(chosen = 0, "model", "view")
2645     For Each record In found
2646         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2647         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2649     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2655     For Each record In records
2656         If record("kind") = "line" Then
2657             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2658                 Set PlanSingle = record
2659                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2668     For Each record In records
2669         If record("kind") = "circle" Then
2670             If NearFlat(record("a"), point) Then
2671                 Set PlanReference = record
2672                 Exit Function
            End If
        End If
    Next record
2676     For Each record In records
2677         If record("kind") = "line" Then
2678             a = record("a")
2679             b = record("b")
2680             runX = b(0) - a(0)
2681             runY = b(1) - a(1)
2682             size = Sqr(runX * runX + runY * runY)
2683             If size > 0.000000001 Then
2684                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2685                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2686                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2687                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2688                         Set PlanReference = record
2689                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened
    ' points, or Nothing when the view cannot show it.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
2701     dx = second(0) - first(0)
2702     dy = second(1) - first(1)
2703     length = Sqr(dx * dx + dy * dy)
2704     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2705     Set lineRecord = PlanSingle(records, first, second)
2706     If Not lineRecord Is Nothing Then
2707         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2709         DimensionPlan.Add lineRecord
2710         Exit Function
    End If
2712     Set one = PlanReference(records, first, dx / length, dy / length)
2713     Set two = PlanReference(records, second, dx / length, dy / length)
2714     If one Is Nothing Or two Is Nothing Then Exit Function
2715     If one Is two Then Exit Function
2716     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2718     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2720     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2724     On Error GoTo Failed
2725     Pick entity, appendSelection, 0
2726     TryPick = True
2727     Exit Function
Failed:
2729     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2736     doc.ClearSelection2 True
2737     If source Is Nothing Then
2738         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2740         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2743         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2745         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2747         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2749     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2751     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2753     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2754         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2756         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2758         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2760         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2761         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2763     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2769     For Each record In plan
2770         If Len(kinds) > 0 Then kinds = kinds & "+"
2771         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2774     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2776     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2778     doc.ClearSelection2 True
2779     Set pickView = view
2780     i = 0
2781     For Each record In plan
2782         If Not TryPick(record("entity"), i > 0) Then
2783             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2785             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2786             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2788         i = i + 1
    Next record
2790     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2792     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2794     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2796     Set display = doc.AddDimension2(textX, textY, 0#)
2797     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2799     Set dimensionValue = display.GetDimension2(0)
2800     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2802     measured = dimensionValue.SystemValue / 0.001
2803     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2805     doc.ClearSelection2 True
2806     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2812     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2814     Set view = drawingInterface.GetFirstView()
2815     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2817         Set display = view.GetFirstDisplayDimension5()
2818         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2820             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2821             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2823             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2825             If seen.Exists(key) Then
2826                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2829                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2832             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2835         Set view = view.GetNextView()
    Loop
2837     For i = LBound(expected) To UBound(expected)
2838         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2840         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2841         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2843             seen.Remove key
        Else
2845             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2849     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2850     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2861     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2863     Set sheetObject = drawingInterface.GetCurrentSheet()
2864     Require sheetObject, "The new drawing has no current sheet"
2865     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2867     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2868     labels = Array("base", "vertical", "beside")
2869     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2870     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2871     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2872     For k = 0 To 2
2873         Set activeView = views(k)
2874         axes(k) = ViewDrop(activeView)
2875         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2877         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2879     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2880     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2881     ReDim expected(UBound(dims))
2882     For index = 0 To UBound(dims)
2883         dimensionItem = dims(index)
2884         expected(index) = CDbl(dimensionItem(0))
2885         chosenView = -1
2886         For k = 0 To 2
2887             If Not cacheDone(k) Then
2888                 Set activeView = views(k)
2889                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2890                 cacheDone(k) = True
            End If
2892             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2893             If Not plan Is Nothing Then
2894                 chosenView = k
2895                 Exit For
            End If
        Next k
2898         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2899         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2901         outline = activeView.GetOutline()
2902         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2903         text = ""
    stepLabel = currentIdentity & ": Count"
2905         For k = 0 To plan.Count - 1
2906             If k > 0 Then text = text & " + "
2907             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2910         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2912     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2919     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2921     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2922     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2924     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2925     If Err.Number = 0 Then SaveFile path
2926     failureNumber = Err.Number
2927     failure = Err.Description
2928     failingStep = stepLabel
2929     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2931     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2932     stepLabel = failingStep
2933     On Error GoTo 0
2934     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2935     stepLabel = currentIdentity & ": DXF file check"
2936     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2938     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2940     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2942     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2947     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2948     Set BreakCornerFeature = NewestFeature()
2949     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2951     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2957     Set FoldedFlatPattern = FindFeature("FlatPattern")
2958     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2960     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2961     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2962     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2974     along = distance: across = distance * Tan(angle)
2975     If wantFlipped Then
2976         wanted = across: other = along
    Else
2978         wanted = along: other = across
    End If
2980     flipBit = wantFlipped
2981     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2983         doc.ClearSelection2 True
2984         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2985         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2987         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2988         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2989         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2991         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2992         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2993         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2994         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2995         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2997         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2999         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3001         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3002         flipBit = Not flipBit
    Next attempt
3004     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3005     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3012     RecordMitigation "fillet3-variable-doc-example", True, True
3013     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3015     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3017         doc.ClearSelection2 True
3018         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3021     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3022     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3033     RecordMitigation "fillet-variable-featuredata", True, True
3034     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3035     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3036     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3038     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3040     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3041     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3043     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3044     Set edgeArray(0) = edge
3045     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3047     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3049     count = filletData.FilletItemsCount
3050     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3052         RecordMitigation "fillet-variable-access-selections", True, True
3053         firstCount = count
3054         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3055         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3057         accessed = filletData.AccessSelections(doc, Nothing)
3058         failureNumber = Err.Number
3059         failure = Err.Description
3060         Err.Clear
3061         On Error GoTo 0
3062         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3066             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3067             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3069         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3071         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3073         count = filletData.FilletItemsCount
3074         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3076             If accessed Then filletData.ReleaseSelectionAccess
3077             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3079         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3082     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3084     Set ends(1) = edge.GetEndVertex()
3085     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3087         Set filletItem = filletData.GetFilletItemAtIndex(index)
3088         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3089         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3091         point = filletItem.GetPoint()
3092         failure = Err.Description
3093         If Err.Number <> 0 Then point = Empty
3094         Err.Clear
3095         On Error GoTo 0
3096         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3097         matched = -1
3098         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3100             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3102         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3103         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3104         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3106         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3109     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3111     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3112     If VariableFilletFeatureData Is Nothing Then
3113         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3115         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3120     If value Then
3121         YesNo = "True"
    Else
3123         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3132     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3134     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3136     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3137     If selected Or after = before + 1 Then
3138         If Not selected Then
3139             RecordMitigation "feature-select2-false-but-selected", True, True
3140             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3142         Exit Sub
    End If
3144     If Len(byNameType) > 0 Then
3145         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3147         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3149         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3150             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3151             Exit Sub
        End If
    End If
3154     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3160     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3161     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3163         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3165         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3167         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3168         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3169         If grew = 1 Then
3170             If i > 0 Then
3171                 RecordMitigation "start-point-select-type", True, True
3172                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3174             Exit Sub
        End If
    Next i
3177     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3183     If candidate Is Nothing Then
3184         Set made = NewestFeature()
    Else
3186         Set made = candidate
    End If
3188     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3190     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3192     shown = made.Name
3193     For Each piece In Split(LCase$(wanted), "|")
3194         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3196     If shown = beforeName Or Not found Then
3197         stepLabel = currentIdentity & ": " & apiName
3198         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3200     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3205     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3207     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3211     If returned Then Exit Sub
3212     RecordMitigation "variable-helix-call-returned-false", False, True
3213     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3221     Set helixData = helix.GetDefinition()
3222     If helixData Is Nothing Then
3223         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3224         Exit Sub
    End If
3226     pitchCount = "n/a"
3227     If wantVariable Then
3228         pitchCount = "unreadable"
3229         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3231         pitchCount = CStr(helixData.PitchCount)
3232         If Err.Number <> 0 Then pitchCount = "unreadable"
3233         Err.Clear
3234         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3237     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3239     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3244     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3245     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3247         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3249     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3251         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3253     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3255         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3257     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3258     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3265     doc.ClearSelection2 True
3266     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3267     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3269     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3270     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3271     HelixReadBack made, expected, label, False
3272     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3280     doc.ClearSelection2 True
3281     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3282     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3284     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3286     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3287     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3289         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3292     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3293     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3294     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3295     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3302     doc.ClearSelection2 True
3303     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3304     SelectStartPoint x, y, z
3305     summary = SelectionSummary()
3306     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3308     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3309     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3310     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3316     doc.ClearSelection2 True
3317     sketchPlane = "on_plane"
3318     Require planeFeature, "Profile plane was not built"
3319     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3321     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3323     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3328     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3329     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3330     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3337     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3339     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3341     Set centrePoint = circleSegment.GetCenterPoint2()
3342     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3344     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3346     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3348     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3350     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3352     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3353     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3355     doc.SketchAddConstraints "sgATPIERCE"
3356     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3357     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3359     doc.ClearSelection2 True
3360     Exit Sub
Skipped:
3362     reason = Err.Description
3363     On Error Resume Next
3364     RecordMitigation "pierce-relation-skipped", True, True
3365     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3366     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3368     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3372     Select Case index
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
        Case 97: DesignId = "W01a"
        Case 98: DesignId = "W01b"
        Case 99: DesignId = "W01c"
        Case 100: DesignId = "W01d"
        Case 101: DesignId = "W01e"
        Case 102: DesignId = "W01f"
        Case 103: DesignId = "W01g"
        Case 104: DesignId = "W01h"
        Case 105: DesignId = "D04a"
        Case 106: DesignId = "D05a"
    End Select
End Function

Private Function Unsupported(ByVal index As Long) As String
3484     Select Case index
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
        Case 48: Unsupported = "sheetmetal flange bend transition: IEdgeFlangeFeatureData has no bend-transition member (read from the interop: 26 members in sldworks 25.5.0 / SolidWorks 2017, 30 in 32.1.0 / 2024; the four added in 2024 are AngleReference, LockAngle, PerpendicularToFace and NormalToFlangePlane, and none is a bend transition; the others cover relief type, ratio, width and depth only); not mapped"
        Case 49: Unsupported = ""
        Case 50: Unsupported = ""
        Case 51: Unsupported = ""
        Case 52: Unsupported = ""
        Case 53: Unsupported = ""
        Case 54: Unsupported = ""
        Case 55: Unsupported = ""
        Case 56: Unsupported = ""
        Case 57: Unsupported = "sheetmetal hem double: CreateDefinition has no hem to create (swFeatureNameID_e has no hem member: its values end at swFmCrossBreak = 86 in swconst 25.5.0 / SolidWorks 2017 and swFmMateController = 127 in 32.1.0 / 2024; swFmBaseFlange = 34 and swFmEdgeFlange = 37 are there, none is a hem), so there is no way to get the PropertyManager defaults the recipe leaves ""as they come"". IHemFeatureData exists in both but only as the data of a hem that is already built (IFeature.GetDefinition). The one creation call, InsertSheetMetalHem2, needs explicit length, gap, angle and radius; not guessed"
        Case 58: Unsupported = "sheetmetal hem teardrop: CreateDefinition has no hem to create (swFeatureNameID_e has no hem member: its values end at swFmCrossBreak = 86 in swconst 25.5.0 / SolidWorks 2017 and swFmMateController = 127 in 32.1.0 / 2024; swFmBaseFlange = 34 and swFmEdgeFlange = 37 are there, none is a hem), so there is no way to get the PropertyManager defaults the recipe leaves ""as they come"". IHemFeatureData exists in both but only as the data of a hem that is already built (IFeature.GetDefinition). The one creation call, InsertSheetMetalHem2, needs explicit length, gap, angle and radius; not guessed"
        Case 59: Unsupported = "sheetmetal hem rolled: CreateDefinition has no hem to create (swFeatureNameID_e has no hem member: its values end at swFmCrossBreak = 86 in swconst 25.5.0 / SolidWorks 2017 and swFmMateController = 127 in 32.1.0 / 2024; swFmBaseFlange = 34 and swFmEdgeFlange = 37 are there, none is a hem), so there is no way to get the PropertyManager defaults the recipe leaves ""as they come"". IHemFeatureData exists in both but only as the data of a hem that is already built (IFeature.GetDefinition). The one creation call, InsertSheetMetalHem2, needs explicit length, gap, angle and radius; not guessed"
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
        Case 98: Unsupported = ""
        Case 99: Unsupported = ""
        Case 100: Unsupported = ""
        Case 101: Unsupported = ""
        Case 102: Unsupported = ""
        Case 103: Unsupported = ""
        Case 104: Unsupported = ""
        Case 105: Unsupported = ""
        Case 106: Unsupported = ""
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
3596     Select Case index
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
3608     Select Case index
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
        Case 99: Build99
        Case 100: Build100
        Case 101: Build101
        Case 102: Build102
        Case 103: Build103
        Case 104: Build104
        Case 105: Build105
        Case 106: Build106
    End Select
End Sub

Private Sub VerifyDesign(ByVal index As Long)
3720     checkFailures = ""
3721     checkReport = ""
3722     Select Case index
        Case 0
3724             ExpectVolume 6000.0#
3725             ExpectBound 0, -1, -10.0#
3726             ExpectBound 1, -1, -15.0#
3727             ExpectBound 2, -1, 0.0#
3728             ExpectBound 0, 1, 10.0#
3729             ExpectBound 1, 1, 15.0#
3730             ExpectBound 2, 1, 10.0#
        Case 1
3732             ExpectVolume 7200.0#
3733             ExpectBound 0, -1, -10.0#
3734             ExpectBound 1, -1, -15.0#
3735             ExpectBound 2, -1, 0.0#
3736             ExpectBound 0, 1, 10.0#
3737             ExpectBound 1, 1, 15.0#
3738             ExpectBound 2, 1, 12.0#
        Case 2
3740             ExpectVolume 62831.85#
3741             ExpectBound 0, -1, -30.0#
3742             ExpectBound 1, -1, -30.0#
3743             ExpectBound 2, -1, 0.0#
3744             ExpectBound 0, 1, 30.0#
3745             ExpectBound 1, 1, 30.0#
3746             ExpectBound 2, 1, 40.0#
        Case 3
3748             ExpectVolume 47123.89#
3749             ExpectBound 2, -1, 0.0#
3750             ExpectBound 2, 1, 40.0#
        Case 4
3752             ExpectVolume 5803.65#
3753             ExpectBound 0, -1, -10.0#
3754             ExpectBound 1, -1, -15.0#
3755             ExpectBound 2, -1, 0.0#
3756             ExpectBound 0, 1, 10.0#
3757             ExpectBound 1, 1, 15.0#
3758             ExpectBound 2, 1, 10.0#
        Case 5
3760             ExpectVolume 5671.7#
3761             ExpectBound 0, -1, -10.0#
3762             ExpectBound 1, -1, -15.0#
3763             ExpectBound 2, -1, 0.0#
3764             ExpectBound 0, 1, 10.0#
3765             ExpectBound 1, 1, 15.0#
3766             ExpectBound 2, 1, 10.0#
        Case 6
3768             ExpectVolume 5991.42#
3769             ExpectBound 0, -1, -10.0#
3770             ExpectBound 1, -1, -15.0#
3771             ExpectBound 2, -1, 0.0#
3772             ExpectBound 0, 1, 10.0#
3773             ExpectBound 1, 1, 15.0#
3774             ExpectBound 2, 1, 10.0#
        Case 7
3776             ExpectVolume 5980.69#
3777             ExpectBound 0, -1, -10.0#
3778             ExpectBound 1, -1, -15.0#
3779             ExpectBound 2, -1, 0.0#
3780             ExpectBound 0, 1, 10.0#
3781             ExpectBound 1, 1, 15.0#
3782             ExpectBound 2, 1, 10.0#
        Case 8
3784             ExpectVolume 5982.83#
3785             ExpectBound 0, -1, -10.0#
3786             ExpectBound 1, -1, -15.0#
3787             ExpectBound 2, -1, 0.0#
3788             ExpectBound 0, 1, 10.0#
3789             ExpectBound 1, 1, 15.0#
3790             ExpectBound 2, 1, 10.0#
        Case 9
3792             ExpectBound 0, -1, -10.0#
3793             ExpectBound 1, -1, -15.0#
3794             ExpectBound 2, -1, 0.0#
3795             ExpectBound 0, 1, 10.0#
3796             ExpectBound 1, 1, 15.0#
3797             ExpectBound 2, 1, 10.0#
        Case 10
3799             ExpectBound 0, -1, -10.0#
3800             ExpectBound 1, -1, -15.0#
3801             ExpectBound 2, -1, 0.0#
3802             ExpectBound 0, 1, 10.0#
3803             ExpectBound 1, 1, 15.0#
3804             ExpectBound 2, 1, 10.0#
        Case 11
3806             ExpectVolume 5990.0#
3807             ExpectBound 0, -1, -10.0#
3808             ExpectBound 1, -1, -15.0#
3809             ExpectBound 2, -1, 0.0#
3810             ExpectBound 0, 1, 10.0#
3811             ExpectBound 1, 1, 15.0#
3812             ExpectBound 2, 1, 10.0#
        Case 12
3814             ExpectVolume 5977.5#
3815             ExpectBound 0, -1, -10.0#
3816             ExpectBound 1, -1, -15.0#
3817             ExpectBound 2, -1, 0.0#
3818             ExpectBound 0, 1, 10.0#
3819             ExpectBound 1, 1, 15.0#
3820             ExpectBound 2, 1, 10.0#
        Case 13
3822             ExpectVolume 5980.0#
3823             ExpectBound 0, -1, -10.0#
3824             ExpectBound 1, -1, -15.0#
3825             ExpectBound 2, -1, 0.0#
3826             ExpectBound 0, 1, 10.0#
3827             ExpectBound 1, 1, 15.0#
3828             ExpectBound 2, 1, 10.0#
        Case 14
3830             ExpectVolume 5980.0#
3831             ExpectBound 0, -1, -10.0#
3832             ExpectBound 1, -1, -15.0#
3833             ExpectBound 2, -1, 0.0#
3834             ExpectBound 0, 1, 10.0#
3835             ExpectBound 1, 1, 15.0#
3836             ExpectBound 2, 1, 10.0#
        Case 15
3838             ExpectVolume 5976.91#
3839             ExpectBound 0, -1, -10.0#
3840             ExpectBound 1, -1, -15.0#
3841             ExpectBound 2, -1, 0.0#
3842             ExpectBound 0, 1, 10.0#
3843             ExpectBound 1, 1, 15.0#
3844             ExpectBound 2, 1, 10.0#
        Case 16
3846             ExpectVolume 5976.91#
3847             ExpectBound 0, -1, -10.0#
3848             ExpectBound 1, -1, -15.0#
3849             ExpectBound 2, -1, 0.0#
3850             ExpectBound 0, 1, 10.0#
3851             ExpectBound 1, 1, 15.0#
3852             ExpectBound 2, 1, 10.0#
        Case 17
3854             ExpectVolume 2098.5#
3855             ExpectBound 0, -1, -10.0#
3856             ExpectBound 1, -1, -15.0#
3857             ExpectBound 2, -1, 0.0#
3858             ExpectBound 0, 1, 10.0#
3859             ExpectBound 1, 1, 15.0#
3860             ExpectBound 2, 1, 10.0#
        Case 18
3862             ExpectVolume 2672.0#
3863             ExpectBound 0, -1, -10.0#
3864             ExpectBound 1, -1, -15.0#
3865             ExpectBound 2, -1, 0.0#
3866             ExpectBound 0, 1, 10.0#
3867             ExpectBound 1, 1, 15.0#
3868             ExpectBound 2, 1, 10.0#
        Case 19
3870             ExpectVolume 11623.01#
3871             ExpectBound 0, -1, 0.0#
3872             ExpectBound 1, -1, 0.0#
3873             ExpectBound 2, -1, 0.0#
3874             ExpectBound 0, 1, 60.0#
3875             ExpectBound 1, 1, 40.0#
3876             ExpectBound 2, 1, 5.0#
        Case 20
3878             ExpectVolume 11497.35#
3879             ExpectBound 0, -1, 0.0#
3880             ExpectBound 1, -1, 0.0#
3881             ExpectBound 2, -1, 0.0#
3882             ExpectBound 0, 1, 60.0#
3883             ExpectBound 1, 1, 40.0#
3884             ExpectBound 2, 1, 5.0#
        Case 21
3886             ExpectVolume 13288.94#
3887             ExpectBound 0, -1, -30.0#
3888             ExpectBound 1, -1, -30.0#
3889             ExpectBound 2, -1, 0.0#
3890             ExpectBound 0, 1, 30.0#
3891             ExpectBound 1, 1, 30.0#
3892             ExpectBound 2, 1, 5.0#
        Case 22
3894             ExpectVolume 13006.19#
3895             ExpectBound 0, -1, -30.0#
3896             ExpectBound 1, -1, -30.0#
3897             ExpectBound 2, -1, 0.0#
3898             ExpectBound 0, 1, 30.0#
3899             ExpectBound 1, 1, 30.0#
3900             ExpectBound 2, 1, 5.0#
        Case 23
3902             ExpectVolume 6250.0#
3903             ExpectBound 0, -1, -10.0#
3904             ExpectBound 1, -1, -20.0#
3905             ExpectBound 2, -1, 0.0#
3906             ExpectBound 0, 1, 10.0#
3907             ExpectBound 1, 1, 20.0#
3908             ExpectBound 2, 1, 10.0#
        Case 24
3910             ExpectVolume 6300.0#
3911             ExpectBound 0, -1, -10.0#
3912             ExpectBound 1, -1, -20.0#
3913             ExpectBound 2, -1, 0.0#
3914             ExpectBound 0, 1, 10.0#
3915             ExpectBound 1, 1, 20.0#
3916             ExpectBound 2, 1, 10.0#
        Case 25
3918             ExpectVolume 825.71#
        Case 26
3920             ExpectVolume 1290.17#
        Case 27
3922             ExpectBound 0, -1, -10.0#
3923             ExpectBound 1, -1, -10.0#
3924             ExpectBound 2, -1, 0.0#
3925             ExpectBound 0, 1, 10.0#
3926             ExpectBound 1, 1, 10.0#
3927             ExpectBound 2, 1, 30.0#
        Case 28
3929             ExpectBound 0, -1, -10.0#
3930             ExpectBound 1, -1, -10.0#
3931             ExpectBound 2, -1, 0.0#
3932             ExpectBound 0, 1, 10.0#
3933             ExpectBound 1, 1, 10.0#
3934             ExpectBound 2, 1, 40.0#
        Case 29
3936             ExpectVolume 6000.0#
3937             ExpectSize 0, 20.0#
3938             ExpectSize 1, 30.0#
3939             ExpectSize 2, 10.0#
        Case 30
3941             ExpectVolume 9375.0#
3942             ExpectSize 0, 25.0#
3943             ExpectSize 1, 30.0#
3944             ExpectSize 2, 12.5#
        Case 31
3946             ExpectVolume 392.7#
3947             ExpectBound 0, -1, -5.0#
3948             ExpectBound 1, -1, -5.0#
3949             ExpectBound 2, -1, 15.0#
3950             ExpectBound 0, 1, 5.0#
3951             ExpectBound 1, 1, 5.0#
3952             ExpectBound 2, 1, 20.0#
        Case 32
3954             ExpectVolume 392.7#
3955             ExpectBound 0, -1, -5.0#
3956             ExpectBound 1, -1, -5.0#
3957             ExpectBound 2, -1, 20.0#
3958             ExpectBound 0, 1, 5.0#
3959             ExpectBound 1, 1, 5.0#
3960             ExpectBound 2, 1, 25.0#
        Case 33
3962             ExpectVolume 299.43#
        Case 34
3964             ExpectVolume 318.09#
        Case 35
3966             ExpectVolume 6000.0#
3967             ExpectBound 0, -1, -10.0#
3968             ExpectBound 1, -1, -15.0#
3969             ExpectBound 2, -1, 0.0#
3970             ExpectBound 0, 1, 10.0#
3971             ExpectBound 1, 1, 15.0#
3972             ExpectBound 2, 1, 10.0#
        Case 36
3974             ExpectVolume 6000.0#
3975             ExpectBound 0, -1, -10.0#
3976             ExpectBound 1, -1, -15.0#
3977             ExpectBound 2, -1, 0.0#
3978             ExpectBound 0, 1, 10.0#
3979             ExpectBound 1, 1, 15.0#
3980             ExpectBound 2, 1, 10.0#
        Case 37
3982             ExpectVolume 392.7#
3983             ExpectSize 0, 5.0#
3984             ExpectSize 1, 5.0#
3985             ExpectSize 2, 20.0#
        Case 38
3987             ExpectVolume 12000.0#
3988             ExpectBound 0, -1, 0.0#
3989             ExpectBound 1, -1, 0.0#
3990             ExpectBound 2, -1, 0.0#
3991             ExpectBound 0, 1, 100.0#
3992             ExpectBound 1, 1, 60.0#
3993             ExpectBound 2, 1, 2.0#
3994             ExpectSheet "bend_radius", 1.0#
3995             ExpectSheet "k_factor", 0.44#
3996             ExpectSheet "thickness", 2.0#
        Case 39
3998             ExpectVolume 15000.0#
3999             ExpectBound 0, -1, 0.0#
4000             ExpectBound 1, -1, 0.0#
4001             ExpectBound 2, -1, 0.0#
4002             ExpectBound 0, 1, 100.0#
4003             ExpectBound 1, 1, 60.0#
4004             ExpectBound 2, 1, 2.5#
4005             ExpectSheet "bend_radius", 1.0#
4006             ExpectSheet "k_factor", 0.44#
4007             ExpectSheet "thickness", 2.5#
        Case 40
4009             ExpectVolume 15428.32#
4010             ExpectBound 0, -1, 0.0#
4011             ExpectBound 1, -1, 0.0#
4012             ExpectBound 2, -1, 0.0#
4013             ExpectBound 0, 1, 100.0#
4014             ExpectBound 2, 1, 20.0#
4015             ExpectSheet "bend_radius", 1.0#
4016             ExpectSheet "k_factor", 0.44#
4017             ExpectSheet "thickness", 2.0#
        Case 41
4019             ExpectVolume 16428.32#
4020             ExpectBound 0, -1, 0.0#
4021             ExpectBound 1, -1, 0.0#
4022             ExpectBound 2, -1, 0.0#
4023             ExpectBound 0, 1, 100.0#
4024             ExpectBound 2, 1, 25.0#
4025             ExpectSheet "bend_radius", 1.0#
4026             ExpectSheet "k_factor", 0.44#
4027             ExpectSheet "thickness", 2.0#
        Case 42
4029             ExpectSheet "bend_radius", 1.0#
4030             ExpectSheet "k_factor", 0.44#
4031             ExpectSheet "thickness", 2.0#
        Case 43
4033             ExpectSheet "bend_radius", 1.0#
4034             ExpectSheet "k_factor", 0.44#
4035             ExpectSheet "thickness", 2.0#
        Case 44
4037             ExpectSheet "bend_radius", 1.0#
4038             ExpectSheet "k_factor", 0.44#
4039             ExpectSheet "thickness", 2.0#
        Case 45
4041             ExpectBound 0, -1, 0.0#
4042             ExpectBound 1, -1, 0.0#
4043             ExpectBound 2, -1, 0.0#
4044             ExpectBound 0, 1, 100.0#
4045             ExpectBound 2, 1, 20.0#
4046             ExpectSheet "bend_radius", 1.0#
4047             ExpectSheet "k_factor", 0.44#
4048             ExpectSheet "thickness", 2.0#
        Case 46
4050             ExpectBound 0, -1, 0.0#
4051             ExpectBound 1, -1, 0.0#
4052             ExpectBound 2, -1, 0.0#
4053             ExpectBound 0, 1, 100.0#
4054             ExpectBound 2, 1, 20.0#
4055             ExpectSheet "bend_radius", 1.0#
4056             ExpectSheet "k_factor", 0.44#
4057             ExpectSheet "thickness", 2.0#
        Case 47
4059             ExpectVolume 15428.32#
4060             ExpectBound 0, -1, 0.0#
4061             ExpectBound 1, -1, 0.0#
4062             ExpectBound 2, -1, 0.0#
4063             ExpectBound 0, 1, 100.0#
4064             ExpectBound 2, 1, 20.0#
4065             ExpectSheet "bend_radius", 1.0#
4066             ExpectSheet "k_factor", 0.44#
4067             ExpectSheet "thickness", 2.0#
        Case 49
4069             ExpectBound 0, -1, 0.0#
4070             ExpectBound 1, -1, 0.0#
4071             ExpectBound 2, -1, 0.0#
4072             ExpectBound 2, 1, 20.0#
4073             ExpectSheet "bend_radius", 1.0#
4074             ExpectSheet "k_factor", 0.44#
4075             ExpectSheet "thickness", 2.0#
        Case 50
4077             ExpectBound 0, -1, 0.0#
4078             ExpectBound 1, -1, 0.0#
4079             ExpectBound 2, -1, 0.0#
4080             ExpectBound 2, 1, 20.0#
4081             ExpectSheet "bend_radius", 1.0#
4082             ExpectSheet "k_factor", 0.44#
4083             ExpectSheet "thickness", 2.0#
        Case 51
4085             ExpectBound 0, -1, 0.0#
4086             ExpectBound 1, -1, 0.0#
4087             ExpectBound 2, -1, 0.0#
4088             ExpectBound 2, 1, 20.0#
4089             ExpectSheet "bend_radius", 1.0#
4090             ExpectSheet "k_factor", 0.44#
4091             ExpectSheet "thickness", 2.0#
        Case 52
4093             ExpectBound 0, -1, 0.0#
4094             ExpectBound 1, -1, 0.0#
4095             ExpectBound 2, -1, 0.0#
4096             ExpectBound 2, 1, 20.0#
4097             ExpectSheet "bend_radius", 1.0#
4098             ExpectSheet "k_factor", 0.44#
4099             ExpectSheet "thickness", 2.0#
        Case 53
4101             ExpectBound 0, -1, 0.0#
4102             ExpectBound 1, -1, 0.0#
4103             ExpectBound 2, -1, 0.0#
4104             ExpectBound 2, 1, 20.0#
4105             ExpectSheet "bend_radius", 1.0#
4106             ExpectSheet "k_factor", 0.44#
4107             ExpectSheet "thickness", 2.0#
        Case 54
4109             ExpectBound 0, -1, 0.0#
4110             ExpectBound 1, -1, 0.0#
4111             ExpectBound 2, -1, 0.0#
4112             ExpectBound 2, 1, 20.0#
4113             ExpectSheet "bend_radius", 1.0#
4114             ExpectSheet "k_factor", 0.44#
4115             ExpectSheet "thickness", 2.0#
        Case 55
4117             ExpectVolume 16970.8#
4118             ExpectSheet "bend_radius", 1.0#
4119             ExpectSheet "k_factor", 0.44#
4120             ExpectSheet "thickness", 2.0#
        Case 56
4122             ExpectVolume 17027.88#
4123             ExpectSheet "bend_radius", 1.0#
4124             ExpectSheet "k_factor", 0.44#
4125             ExpectSheet "thickness", 2.0#
        Case 60
4127             ExpectVolume 16970.8#
4128             ExpectSheet "bend_radius", 1.0#
4129             ExpectSheet "k_factor", 0.44#
4130             ExpectSheet "thickness", 2.0#
        Case 61
4132             ExpectSheet "bend_radius", 1.0#
4133             ExpectSheet "k_factor", 0.44#
4134             ExpectSheet "thickness", 2.0#
        Case 62
4136             ExpectBound 0, -1, 0.0#
4137             ExpectBound 1, -1, 0.0#
4138             ExpectBound 2, -1, 0.0#
4139             ExpectBound 2, 1, 20.0#
4140             ExpectSheet "bend_radius", 1.0#
4141             ExpectSheet "k_factor", 0.44#
4142             ExpectSheet "thickness", 2.0#
        Case 63
4144             ExpectVolume 15428.32#
4145             ExpectSheet "bend_radius", 1.0#
4146             ExpectSheet "k_factor", 0.44#
4147             ExpectSheet "thickness", 2.0#
        Case 64
4149             ExpectVolume 15428.32#
4150             ExpectSheet "bend_radius", 1.0#
4151             ExpectSheet "k_factor", 0.44#
4152             ExpectSheet "thickness", 2.0#
        Case 65
4154             ExpectVolume 15428.32#
4155             ExpectSheet "bend_radius", 1.0#
4156             ExpectSheet "k_factor", 0.44#
4157             ExpectSheet "thickness", 2.0#
        Case 66
4159             ExpectVolume 15428.32#
4160             ExpectSheet "bend_radius", 1.0#
4161             ExpectSheet "k_factor", 0.44#
4162             ExpectSheet "thickness", 2.0#
        Case 67
4164             ExpectVolume 11996.14#
4165             ExpectBound 0, -1, 0.0#
4166             ExpectBound 1, -1, 0.0#
4167             ExpectBound 2, -1, 0.0#
4168             ExpectBound 0, 1, 100.0#
4169             ExpectBound 1, 1, 60.0#
4170             ExpectBound 2, 1, 2.0#
4171             ExpectSheet "bend_radius", 1.0#
4172             ExpectSheet "k_factor", 0.44#
4173             ExpectSheet "thickness", 2.0#
        Case 68
4175             ExpectVolume 11989.27#
4176             ExpectBound 0, -1, 0.0#
4177             ExpectBound 1, -1, 0.0#
4178             ExpectBound 2, -1, 0.0#
4179             ExpectBound 0, 1, 100.0#
4180             ExpectBound 1, 1, 60.0#
4181             ExpectBound 2, 1, 2.0#
4182             ExpectSheet "bend_radius", 1.0#
4183             ExpectSheet "k_factor", 0.44#
4184             ExpectSheet "thickness", 2.0#
        Case 69
4186             ExpectVolume 11984.55#
4187             ExpectBound 0, -1, 0.0#
4188             ExpectBound 1, -1, 0.0#
4189             ExpectBound 2, -1, 0.0#
4190             ExpectBound 0, 1, 100.0#
4191             ExpectBound 1, 1, 60.0#
4192             ExpectBound 2, 1, 2.0#
4193             ExpectSheet "bend_radius", 1.0#
4194             ExpectSheet "k_factor", 0.44#
4195             ExpectSheet "thickness", 2.0#
        Case 70
4197             ExpectVolume 11943.45#
4198             ExpectBound 0, -1, 0.0#
4199             ExpectBound 1, -1, 0.0#
4200             ExpectBound 2, -1, 0.0#
4201             ExpectBound 0, 1, 100.0#
4202             ExpectBound 1, 1, 60.0#
4203             ExpectBound 2, 1, 2.0#
4204             ExpectSheet "bend_radius", 1.0#
4205             ExpectSheet "k_factor", 0.44#
4206             ExpectSheet "thickness", 2.0#
        Case 71
4208             ExpectVolume 11830.35#
4209             ExpectBound 0, -1, 0.0#
4210             ExpectBound 1, -1, 0.0#
4211             ExpectBound 2, -1, 0.0#
4212             ExpectBound 0, 1, 100.0#
4213             ExpectBound 1, 1, 60.0#
4214             ExpectBound 2, 1, 2.0#
4215             ExpectSheet "bend_radius", 1.0#
4216             ExpectSheet "k_factor", 0.44#
4217             ExpectSheet "thickness", 2.0#
        Case 72
4219             ExpectVolume 11660.71#
4220             ExpectBound 0, -1, 0.0#
4221             ExpectBound 1, -1, 0.0#
4222             ExpectBound 2, -1, 0.0#
4223             ExpectBound 0, 1, 100.0#
4224             ExpectBound 1, 1, 60.0#
4225             ExpectBound 2, 1, 2.0#
4226             ExpectSheet "bend_radius", 1.0#
4227             ExpectSheet "k_factor", 0.44#
4228             ExpectSheet "thickness", 2.0#
        Case 73
4230             ExpectVolume 11660.71#
4231             ExpectBound 0, -1, 0.0#
4232             ExpectBound 1, -1, 0.0#
4233             ExpectBound 2, -1, 0.0#
4234             ExpectBound 0, 1, 100.0#
4235             ExpectBound 1, 1, 60.0#
4236             ExpectBound 2, 1, 2.0#
4237             ExpectSheet "bend_radius", 1.0#
4238             ExpectSheet "k_factor", 0.44#
4239             ExpectSheet "thickness", 2.0#
        Case 97
4241             ExpectVolume 792.06#
4242             ExpectBound 0, -1, -11.0#
4243             ExpectBound 1, -1, -0.997#
4244             ExpectBound 2, -1, -11.0#
4245             ExpectBound 0, 1, 11.0#
4246             ExpectBound 1, 1, 20.997#
4247             ExpectBound 2, 1, 11.0#
        Case 98
4249             ExpectVolume 792.06#
4250             ExpectBound 0, -1, -11.0#
4251             ExpectBound 1, -1, -20.997#
4252             ExpectBound 2, -1, -11.0#
4253             ExpectBound 0, 1, 11.0#
4254             ExpectBound 1, 1, 0.997#
4255             ExpectBound 2, 1, 11.0#
        Case 99
4257             ExpectVolume 792.06#
4258             ExpectBound 0, -1, -11.0#
4259             ExpectBound 1, -1, -0.997#
4260             ExpectBound 2, -1, -11.0#
4261             ExpectBound 0, 1, 11.0#
4262             ExpectBound 1, 1, 20.997#
4263             ExpectBound 2, 1, 11.0#
        Case 100
4265             ExpectVolume 792.06#
4266             ExpectBound 0, -1, -11.0#
4267             ExpectBound 1, -1, -0.997#
4268             ExpectBound 2, -1, -11.0#
4269             ExpectBound 0, 1, 11.0#
4270             ExpectBound 1, 1, 20.997#
4271             ExpectBound 2, 1, 11.0#
        Case 101
4273             ExpectVolume 792.06#
4274             ExpectBound 0, -1, -11.0#
4275             ExpectBound 1, -1, -0.997#
4276             ExpectBound 2, -1, -11.0#
4277             ExpectBound 0, 1, 11.0#
4278             ExpectBound 1, 1, 20.997#
4279             ExpectBound 2, 1, 11.0#
        Case 102
4281             ExpectVolume 1580.51#
4282             ExpectBound 1, -1, -1.0#
4283             ExpectBound 1, 1, 1.0#
4284             ExpectSize 0, 59.512#
4285             ExpectSize 1, 2.0#
4286             ExpectSize 2, 57.023#
        Case 103
4288             ExpectBound 1, -1, -0.997#
4289             ExpectBound 1, 1, 20.998#
4290             ExpectSize 0, 28.612#
4291             ExpectSize 1, 21.995#
4292             ExpectSize 2, 28.173#
        Case 104
4294             ExpectBound 0, -1, -11.0#
4295             ExpectBound 1, -1, -0.997#
4296             ExpectBound 2, -1, -11.0#
4297             ExpectBound 0, 1, 11.0#
4298             ExpectBound 2, 1, 11.0#
        Case 105
4300             ExpectVolume 9608.63#
4301             ExpectBound 0, -1, 0.0#
4302             ExpectBound 1, -1, 0.0#
4303             ExpectBound 2, -1, 0.0#
4304             ExpectBound 0, 1, 40.0#
4305             ExpectBound 1, 1, 30.0#
4306             ExpectBound 2, 1, 30.0#
    End Select
4308     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4312     Select Case index
        Case 49: CandidateCount = 3
        Case 50: CandidateCount = 3
        Case 51: CandidateCount = 3
        Case 52: CandidateCount = 3
        Case 53: CandidateCount = 3
        Case 54: CandidateCount = 3
        Case 55: CandidateCount = 4
        Case 56: CandidateCount = 4
        Case 60: CandidateCount = 4
        Case 61: CandidateCount = 4
        Case 62: CandidateCount = 3
        Case 86: CandidateCount = 5
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
4329     Select Case index
        Case 49
4331             If number = 1 Then CandidateName = "getcorner-as-object"
4332             If number = 2 Then CandidateName = "collected-corners-readback"
4333             If number = 3 Then CandidateName = "no-readback"
        Case 50
4335             If number = 1 Then CandidateName = "getcorner-as-object"
4336             If number = 2 Then CandidateName = "collected-corners-readback"
4337             If number = 3 Then CandidateName = "no-readback"
        Case 51
4339             If number = 1 Then CandidateName = "getcorner-as-object"
4340             If number = 2 Then CandidateName = "collected-corners-readback"
4341             If number = 3 Then CandidateName = "no-readback"
        Case 52
4343             If number = 1 Then CandidateName = "getcorner-as-object"
4344             If number = 2 Then CandidateName = "collected-corners-readback"
4345             If number = 3 Then CandidateName = "no-readback"
        Case 53
4347             If number = 1 Then CandidateName = "getcorner-as-object"
4348             If number = 2 Then CandidateName = "collected-corners-readback"
4349             If number = 3 Then CandidateName = "no-readback"
        Case 54
4351             If number = 1 Then CandidateName = "getcorner-as-object"
4352             If number = 2 Then CandidateName = "collected-corners-readback"
4353             If number = 3 Then CandidateName = "no-readback"
        Case 55
4355             If number = 1 Then CandidateName = "reverse-false"
4356             If number = 2 Then CandidateName = "reverse-true"
4357             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4358             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4360             If number = 1 Then CandidateName = "reverse-false"
4361             If number = 2 Then CandidateName = "reverse-true"
4362             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4363             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4365             If number = 1 Then CandidateName = "reverse-false"
4366             If number = 2 Then CandidateName = "reverse-true"
4367             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4368             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4370             If number = 1 Then CandidateName = "reverse-false"
4371             If number = 2 Then CandidateName = "reverse-true"
4372             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4373             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4375             If number = 1 Then CandidateName = "getcorner-as-object"
4376             If number = 2 Then CandidateName = "collected-corners-readback"
4377             If number = 3 Then CandidateName = "no-readback"
        Case 86
4379             If number = 1 Then CandidateName = "edge-distance-align1"
4380             If number = 2 Then CandidateName = "edge-distance-align2"
4381             If number = 3 Then CandidateName = "face-distance-align1"
4382             If number = 4 Then CandidateName = "face-distance-align2"
4383             If number = 5 Then CandidateName = "face-distance-flip"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4388     Select Case index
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
        Case 99: IsAssembly = False
        Case 100: IsAssembly = False
        Case 101: IsAssembly = False
        Case 102: IsAssembly = False
        Case 103: IsAssembly = False
        Case 104: IsAssembly = False
        Case 105: IsAssembly = False
        Case 106: IsAssembly = False
    End Select
End Function

Private Function IsDrawing(ByVal index As Long) As Boolean
4500     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4504     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4510     Select Case index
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
4586             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4587             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4589             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4590             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4592             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4593             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4595             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4596             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4598             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4599             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4601             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4602             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4604             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4605             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4607             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4608             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4610             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4611             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4613             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4614             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4616             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4617             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4619             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4620             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4622             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4623             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4625             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4626             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4628             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4629             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4631             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4632             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4634             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4635             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4637             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4638             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4640             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4641             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4643             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4644             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4646             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4647             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4649             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4650             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4652             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4653             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
        Case 99
        Case 100
        Case 101
        Case 102
        Case 103
        Case 104
        Case 105
        Case 106
4664             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4673     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4676     doc.ClearSelection2 True
4677     StartSketch "XY", Nothing, 0.0#
4678     p = LocalPoint(0.0#, 0.0#, 0.0#)
4679     q = p
4680     p(0) = p(0) - 0.01#
4681     p(1) = p(1) - 0.015#
4682     q(0) = q(0) + 0.01#
4683     q(1) = q(1) + 0.015#
4684     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4685     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4687     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4688     EndEntity
4689     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4690     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4691     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4693     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4695     doc.SketchManager.InsertSketch True
4696     Set feature = NewestFeature()
4697     Remember "0", feature
4698     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4701     doc.ClearSelection2 True
4702     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4704     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4706     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4707     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4715     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4718     doc.ClearSelection2 True
4719     StartSketch "XY", Nothing, 0.0#
4720     p = LocalPoint(0.0#, 0.0#, 0.0#)
4721     q = p
4722     p(0) = p(0) - 0.01#
4723     p(1) = p(1) - 0.015#
4724     q(0) = q(0) + 0.01#
4725     q(1) = q(1) + 0.015#
4726     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4727     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4729     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4730     EndEntity
4731     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4732     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4733     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4737     doc.SketchManager.InsertSketch True
4738     Set feature = NewestFeature()
4739     Remember "0", feature
4740     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4743     doc.ClearSelection2 True
4744     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4746     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4748     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4749     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4758     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4761     doc.ClearSelection2 True
4762     StartSketch "XZ", Nothing, 0.0#
4763     p = LocalPoint(0.02#, 0.0#, 0.0#)
4764     q = LocalPoint(0.03#, 0.0#, 0.04#)
4765     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4766     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4768     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4769     EndEntity
4770     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4771     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4772     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4774     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4776     doc.SketchManager.InsertSketch True
4777     Set feature = NewestFeature()
4778     Remember "0", feature
4779     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4782     doc.ClearSelection2 True
4783     Set feature = Ref("last")
4784     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4786     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4788     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4790     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4792     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4793     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4802     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4805     doc.ClearSelection2 True
4806     StartSketch "XZ", Nothing, 0.0#
4807     p = LocalPoint(0.02#, 0.0#, 0.0#)
4808     q = LocalPoint(0.03#, 0.0#, 0.04#)
4809     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4810     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4812     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4813     EndEntity
4814     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4815     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4816     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4818     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4820     doc.SketchManager.InsertSketch True
4821     Set feature = NewestFeature()
4822     Remember "0", feature
4823     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4826     doc.ClearSelection2 True
4827     Set feature = Ref("last")
4828     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4832     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4834     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4836     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4837     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4846     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4849     doc.ClearSelection2 True
4850     StartSketch "XY", Nothing, 0.0#
4851     p = LocalPoint(0.0#, 0.0#, 0.0#)
4852     q = p
4853     p(0) = p(0) - 0.01#
4854     p(1) = p(1) - 0.015#
4855     q(0) = q(0) + 0.01#
4856     q(1) = q(1) + 0.015#
4857     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4858     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4860     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4861     EndEntity
4862     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4863     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4864     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4866     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4868     doc.SketchManager.InsertSketch True
4869     Set feature = NewestFeature()
4870     Remember "0", feature
4871     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4874     doc.ClearSelection2 True
4875     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4877     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4879     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4880     Remember "1", feature
4881     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4884     doc.ClearSelection2 True
4885     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4886     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4888     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4889     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4898     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4901     doc.ClearSelection2 True
4902     StartSketch "XY", Nothing, 0.0#
4903     p = LocalPoint(0.0#, 0.0#, 0.0#)
4904     q = p
4905     p(0) = p(0) - 0.01#
4906     p(1) = p(1) - 0.015#
4907     q(0) = q(0) + 0.01#
4908     q(1) = q(1) + 0.015#
4909     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4910     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4912     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4913     EndEntity
4914     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4915     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4916     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4920     doc.SketchManager.InsertSketch True
4921     Set feature = NewestFeature()
4922     Remember "0", feature
4923     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4926     doc.ClearSelection2 True
4927     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4929     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4931     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4932     Remember "1", feature
4933     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4936     doc.ClearSelection2 True
4937     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4938     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4940     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4941     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4949     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4952     doc.ClearSelection2 True
4953     StartSketch "XY", Nothing, 0.0#
4954     p = LocalPoint(0.0#, 0.0#, 0.0#)
4955     q = p
4956     p(0) = p(0) - 0.01#
4957     p(1) = p(1) - 0.015#
4958     q(0) = q(0) + 0.01#
4959     q(1) = q(1) + 0.015#
4960     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4961     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4963     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4964     EndEntity
4965     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4966     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4967     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4971     doc.SketchManager.InsertSketch True
4972     Set feature = NewestFeature()
4973     Remember "0", feature
4974     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4977     doc.ClearSelection2 True
4978     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4980     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4982     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4983     Remember "1", feature
4984     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4987     doc.ClearSelection2 True
4988     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4990     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4991     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4992     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5000     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5003     doc.ClearSelection2 True
5004     StartSketch "XY", Nothing, 0.0#
5005     p = LocalPoint(0.0#, 0.0#, 0.0#)
5006     q = p
5007     p(0) = p(0) - 0.01#
5008     p(1) = p(1) - 0.015#
5009     q(0) = q(0) + 0.01#
5010     q(1) = q(1) + 0.015#
5011     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5012     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5014     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5015     EndEntity
5016     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5017     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5018     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5022     doc.SketchManager.InsertSketch True
5023     Set feature = NewestFeature()
5024     Remember "0", feature
5025     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5028     doc.ClearSelection2 True
5029     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5031     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5033     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5034     Remember "1", feature
5035     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5038     doc.ClearSelection2 True
5039     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5041     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5042     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5043     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5051     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5054     doc.ClearSelection2 True
5055     StartSketch "XY", Nothing, 0.0#
5056     p = LocalPoint(0.0#, 0.0#, 0.0#)
5057     q = p
5058     p(0) = p(0) - 0.01#
5059     p(1) = p(1) - 0.015#
5060     q(0) = q(0) + 0.01#
5061     q(1) = q(1) + 0.015#
5062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5063     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5065     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5066     EndEntity
5067     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5068     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5069     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5071     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5073     doc.SketchManager.InsertSketch True
5074     Set feature = NewestFeature()
5075     Remember "0", feature
5076     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5079     doc.ClearSelection2 True
5080     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5082     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5084     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5085     Remember "1", feature
5086     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5089     doc.ClearSelection2 True
5090     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5091     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5093     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5094     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5095     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5105     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5108     doc.ClearSelection2 True
5109     StartSketch "XY", Nothing, 0.0#
5110     p = LocalPoint(0.0#, 0.0#, 0.0#)
5111     q = p
5112     p(0) = p(0) - 0.01#
5113     p(1) = p(1) - 0.015#
5114     q(0) = q(0) + 0.01#
5115     q(1) = q(1) + 0.015#
5116     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5117     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5119     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5120     EndEntity
5121     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5122     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5123     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5125     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5127     doc.SketchManager.InsertSketch True
5128     Set feature = NewestFeature()
5129     Remember "0", feature
5130     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5133     doc.ClearSelection2 True
5134     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5136     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5138     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5139     Remember "1", feature
5140     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5143     doc.ClearSelection2 True
5144     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5145     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5146     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5147     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5149     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5150     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5151     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5152     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5153     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5163     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5166     doc.ClearSelection2 True
5167     StartSketch "XY", Nothing, 0.0#
5168     p = LocalPoint(0.0#, 0.0#, 0.0#)
5169     q = p
5170     p(0) = p(0) - 0.01#
5171     p(1) = p(1) - 0.015#
5172     q(0) = q(0) + 0.01#
5173     q(1) = q(1) + 0.015#
5174     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5175     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5177     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5178     EndEntity
5179     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5180     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5181     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5183     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5185     doc.SketchManager.InsertSketch True
5186     Set feature = NewestFeature()
5187     Remember "0", feature
5188     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5191     doc.ClearSelection2 True
5192     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5194     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5196     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5197     Remember "1", feature
5198     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5201     doc.ClearSelection2 True
5202     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5203     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5204     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5205     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5207     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5208     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5209     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5210     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5211     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5219     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5222     doc.ClearSelection2 True
5223     StartSketch "XY", Nothing, 0.0#
5224     p = LocalPoint(0.0#, 0.0#, 0.0#)
5225     q = p
5226     p(0) = p(0) - 0.01#
5227     p(1) = p(1) - 0.015#
5228     q(0) = q(0) + 0.01#
5229     q(1) = q(1) + 0.015#
5230     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5231     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5233     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5234     EndEntity
5235     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5236     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5237     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5239     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5241     doc.SketchManager.InsertSketch True
5242     Set feature = NewestFeature()
5243     Remember "0", feature
5244     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5247     doc.ClearSelection2 True
5248     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5250     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5252     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5253     Remember "1", feature
5254     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5257     doc.ClearSelection2 True
5258     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5260     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5261     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5262     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5270     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5273     doc.ClearSelection2 True
5274     StartSketch "XY", Nothing, 0.0#
5275     p = LocalPoint(0.0#, 0.0#, 0.0#)
5276     q = p
5277     p(0) = p(0) - 0.01#
5278     p(1) = p(1) - 0.015#
5279     q(0) = q(0) + 0.01#
5280     q(1) = q(1) + 0.015#
5281     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5282     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5284     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5285     EndEntity
5286     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5287     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5288     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5290     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5292     doc.SketchManager.InsertSketch True
5293     Set feature = NewestFeature()
5294     Remember "0", feature
5295     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5298     doc.ClearSelection2 True
5299     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5301     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5303     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5304     Remember "1", feature
5305     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5308     doc.ClearSelection2 True
5309     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5311     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5312     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5313     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5321     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5324     doc.ClearSelection2 True
5325     StartSketch "XY", Nothing, 0.0#
5326     p = LocalPoint(0.0#, 0.0#, 0.0#)
5327     q = p
5328     p(0) = p(0) - 0.01#
5329     p(1) = p(1) - 0.015#
5330     q(0) = q(0) + 0.01#
5331     q(1) = q(1) + 0.015#
5332     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5333     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5335     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5336     EndEntity
5337     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5338     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5339     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5341     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5343     doc.SketchManager.InsertSketch True
5344     Set feature = NewestFeature()
5345     Remember "0", feature
5346     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5349     doc.ClearSelection2 True
5350     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5352     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5354     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5355     Remember "1", feature
5356     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5359     doc.ClearSelection2 True
5360     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5361     If swMajor >= 34 Then
5362         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5364         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5367         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5369     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5370     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
5413     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5416     doc.ClearSelection2 True
5417     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5418     If swMajor >= 34 Then
5419         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5421         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5424         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5426     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5427     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5435     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5438     doc.ClearSelection2 True
5439     StartSketch "XY", Nothing, 0.0#
5440     p = LocalPoint(0.0#, 0.0#, 0.0#)
5441     q = p
5442     p(0) = p(0) - 0.01#
5443     p(1) = p(1) - 0.015#
5444     q(0) = q(0) + 0.01#
5445     q(1) = q(1) + 0.015#
5446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5447     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5449     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5450     EndEntity
5451     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5452     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5453     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5455     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5457     doc.SketchManager.InsertSketch True
5458     Set feature = NewestFeature()
5459     Remember "0", feature
5460     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5463     doc.ClearSelection2 True
5464     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5466     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5468     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5469     Remember "1", feature
5470     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5473     doc.ClearSelection2 True
5474     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5475     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5476     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5484     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5487     doc.ClearSelection2 True
5488     StartSketch "XY", Nothing, 0.0#
5489     p = LocalPoint(0.0#, 0.0#, 0.0#)
5490     q = p
5491     p(0) = p(0) - 0.01#
5492     p(1) = p(1) - 0.015#
5493     q(0) = q(0) + 0.01#
5494     q(1) = q(1) + 0.015#
5495     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5496     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5498     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5499     EndEntity
5500     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5501     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5502     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5504     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5506     doc.SketchManager.InsertSketch True
5507     Set feature = NewestFeature()
5508     Remember "0", feature
5509     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5512     doc.ClearSelection2 True
5513     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5515     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5517     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5518     Remember "1", feature
5519     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5522     doc.ClearSelection2 True
5523     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5524     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5525     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5533     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5536     doc.ClearSelection2 True
5537     StartSketch "XY", Nothing, 0.0#
5538     p = LocalPoint(0.0#, 0.0#, 0.0#)
5539     q = p
5540     p(0) = p(0) - 0.01#
5541     p(1) = p(1) - 0.015#
5542     q(0) = q(0) + 0.01#
5543     q(1) = q(1) + 0.015#
5544     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5545     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5547     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5548     EndEntity
5549     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5550     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5551     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5553     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5555     doc.SketchManager.InsertSketch True
5556     Set feature = NewestFeature()
5557     Remember "0", feature
5558     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5561     doc.ClearSelection2 True
5562     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5564     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5566     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5567     Remember "1", feature
5568     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5571     doc.ClearSelection2 True
5572     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5574     doc.InsertFeatureShell 0.0015#, False
5575     Set feature = NewestFeature()
5576     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5578     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5579     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5587     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5590     doc.ClearSelection2 True
5591     StartSketch "XY", Nothing, 0.0#
5592     p = LocalPoint(0.0#, 0.0#, 0.0#)
5593     q = p
5594     p(0) = p(0) - 0.01#
5595     p(1) = p(1) - 0.015#
5596     q(0) = q(0) + 0.01#
5597     q(1) = q(1) + 0.015#
5598     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5599     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5601     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5602     EndEntity
5603     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5604     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5605     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5609     doc.SketchManager.InsertSketch True
5610     Set feature = NewestFeature()
5611     Remember "0", feature
5612     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5615     doc.ClearSelection2 True
5616     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5618     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5620     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5621     Remember "1", feature
5622     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5625     doc.ClearSelection2 True
5626     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5628     doc.InsertFeatureShell 0.002#, False
5629     Set feature = NewestFeature()
5630     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5632     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5633     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5644     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5647     doc.ClearSelection2 True
5648     StartSketch "XY", Nothing, 0.0#
5649     p = LocalPoint(0.0#, 0.0#, 0.0#)
5650     q = LocalPoint(0.06#, 0.04#, 0.0#)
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
5665     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5668     doc.ClearSelection2 True
5669     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5671     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5673     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5674     Remember "1", feature
5675     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5678     doc.ClearSelection2 True
5679     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5680     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5682     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5683     Remember "hole", feature
5684     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5687     doc.ClearSelection2 True
5688     Set axis1 = WorldAxis(1, 0, 0)
5689     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5691     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5693     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5695     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5696     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5698     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5700     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5701     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5712     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5715     doc.ClearSelection2 True
5716     StartSketch "XY", Nothing, 0.0#
5717     p = LocalPoint(0.0#, 0.0#, 0.0#)
5718     q = LocalPoint(0.06#, 0.04#, 0.0#)
5719     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5720     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5722     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5723     EndEntity
5724     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5725     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5726     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5728     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5730     doc.SketchManager.InsertSketch True
5731     Set feature = NewestFeature()
5732     Remember "0", feature
5733     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5736     doc.ClearSelection2 True
5737     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5739     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5741     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5742     Remember "1", feature
5743     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5746     doc.ClearSelection2 True
5747     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5748     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5750     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5751     Remember "hole", feature
5752     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5755     doc.ClearSelection2 True
5756     Set axis1 = WorldAxis(1, 0, 0)
5757     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5759     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5761     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5763     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5764     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5766     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5768     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5769     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5778     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5781     doc.ClearSelection2 True
5782     StartSketch "XY", Nothing, 0.0#
5783     p = LocalPoint(0.0#, 0.0#, 0.0#)
5784     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5785     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5787     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5788     EndEntity
5789     Require segment, "Sketch entity creation failed"
5790     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5792     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5794     doc.SketchManager.InsertSketch True
5795     Set feature = NewestFeature()
5796     Remember "0", feature
5797     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5800     doc.ClearSelection2 True
5801     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5803     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5805     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5806     Remember "1", feature
5807     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5810     doc.ClearSelection2 True
5811     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5812     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5814     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5815     Remember "hole", feature
5816     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5819     doc.ClearSelection2 True
5820     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5824     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5825     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5827     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5829     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5830     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5839     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5842     doc.ClearSelection2 True
5843     StartSketch "XY", Nothing, 0.0#
5844     p = LocalPoint(0.0#, 0.0#, 0.0#)
5845     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5846     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5848     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5849     EndEntity
5850     Require segment, "Sketch entity creation failed"
5851     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5853     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5855     doc.SketchManager.InsertSketch True
5856     Set feature = NewestFeature()
5857     Remember "0", feature
5858     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5861     doc.ClearSelection2 True
5862     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5864     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5866     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5867     Remember "1", feature
5868     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5871     doc.ClearSelection2 True
5872     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5873     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5875     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5876     Remember "hole", feature
5877     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5880     doc.ClearSelection2 True
5881     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5883     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5885     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5886     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5888     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5890     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5891     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5899     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5902     doc.ClearSelection2 True
5903     StartSketch "XY", Nothing, 0.0#
5904     p = LocalPoint(0.0#, 0.0#, 0.0#)
5905     q = p
5906     p(0) = p(0) - 0.01#
5907     p(1) = p(1) - 0.015#
5908     q(0) = q(0) + 0.01#
5909     q(1) = q(1) + 0.015#
5910     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5911     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5913     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5914     EndEntity
5915     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5916     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5917     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5919     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5921     doc.SketchManager.InsertSketch True
5922     Set feature = NewestFeature()
5923     Remember "0", feature
5924     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5927     doc.ClearSelection2 True
5928     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5930     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5932     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5933     Remember "1", feature
5934     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5937     doc.ClearSelection2 True
5938     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5939     p = LocalPoint(0.0#, 0.015#, 0.005#)
5940     q = p
5941     p(0) = p(0) - 0.0025#
5942     p(1) = p(1) - 0.0025#
5943     q(0) = q(0) + 0.0025#
5944     q(1) = q(1) + 0.0025#
5945     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5946     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5948     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5949     EndEntity
5950     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5951     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5952     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5956     doc.SketchManager.InsertSketch True
5957     Set feature = NewestFeature()
5958     Remember "boss_profile", feature
5959     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5962     doc.ClearSelection2 True
5963     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5965     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5967     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5968     Remember "boss", feature
5969     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5972     doc.ClearSelection2 True
5973     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5975     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5977     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5978     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5980     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5982     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5983     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5991     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5994     doc.ClearSelection2 True
5995     StartSketch "XY", Nothing, 0.0#
5996     p = LocalPoint(0.0#, 0.0#, 0.0#)
5997     q = p
5998     p(0) = p(0) - 0.01#
5999     p(1) = p(1) - 0.015#
6000     q(0) = q(0) + 0.01#
6001     q(1) = q(1) + 0.015#
6002     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6003     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6005     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6006     EndEntity
6007     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6008     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6009     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6011     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6013     doc.SketchManager.InsertSketch True
6014     Set feature = NewestFeature()
6015     Remember "0", feature
6016     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6019     doc.ClearSelection2 True
6020     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6022     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6024     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6025     Remember "1", feature
6026     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6029     doc.ClearSelection2 True
6030     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6031     p = LocalPoint(0.0#, 0.015#, 0.005#)
6032     q = p
6033     p(0) = p(0) - 0.003#
6034     p(1) = p(1) - 0.0025#
6035     q(0) = q(0) + 0.003#
6036     q(1) = q(1) + 0.0025#
6037     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6038     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6040     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6041     EndEntity
6042     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6043     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6044     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6048     doc.SketchManager.InsertSketch True
6049     Set feature = NewestFeature()
6050     Remember "boss_profile", feature
6051     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6054     doc.ClearSelection2 True
6055     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6057     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6059     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6060     Remember "boss", feature
6061     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6064     doc.ClearSelection2 True
6065     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6067     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6069     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6070     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6072     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6074     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6075     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6084     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6085     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6087     doc.ClearSelection2 True
6088     StartSketch "XY", Nothing, 0.0#
6089     p = LocalPoint(0.0#, 0.0#, 0.0#)
6090     q = LocalPoint(0.03#, 0.0#, 0.0#)
6091     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6092     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6094     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6095     EndEntity
6096     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6098     segment.ConstructionGeometry = False
6099     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6100     p = LocalPoint(0.03#, 0.0#, 0.0#)
6101     q = LocalPoint(0.04#, 0.01#, 0.0#)
6102     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6104     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6106     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6107     EndEntity
6108     Require segment, "Sketch entity creation failed"
6109     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6110     p = LocalPoint(0.04#, 0.01#, 0.0#)
6111     q = LocalPoint(0.04#, 0.03#, 0.0#)
6112     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6113     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6115     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6116     EndEntity
6117     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6119     segment.ConstructionGeometry = False
6120     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6122     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6124     doc.SketchManager.InsertSketch True
6125     Set feature = NewestFeature()
6126     Remember "path", feature
6127     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6130     doc.ClearSelection2 True
6131     StartSketch "YZ", Nothing, 0.0#
6132     p = LocalPoint(0.0#, 0.0#, 0.0#)
6133     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6134     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6136     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6137     EndEntity
6138     Require segment, "Sketch entity creation failed"
6139     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6141     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6143     doc.SketchManager.InsertSketch True
6144     Set feature = NewestFeature()
6145     Remember "profile", feature
6146     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6149     doc.ClearSelection2 True
6150     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6152     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6153     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6155     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6157     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6158     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6167     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6170     doc.ClearSelection2 True
6171     StartSketch "XY", Nothing, 0.0#
6172     p = LocalPoint(0.0#, 0.0#, 0.0#)
6173     q = LocalPoint(0.03#, 0.0#, 0.0#)
6174     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6175     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6177     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6178     EndEntity
6179     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6181     segment.ConstructionGeometry = False
6182     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6183     p = LocalPoint(0.03#, 0.0#, 0.0#)
6184     q = LocalPoint(0.04#, 0.01#, 0.0#)
6185     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6186     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6187     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6189     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6190     EndEntity
6191     Require segment, "Sketch entity creation failed"
6192     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6193     p = LocalPoint(0.04#, 0.01#, 0.0#)
6194     q = LocalPoint(0.04#, 0.03#, 0.0#)
6195     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6196     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6198     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6199     EndEntity
6200     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6202     segment.ConstructionGeometry = False
6203     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6207     doc.SketchManager.InsertSketch True
6208     Set feature = NewestFeature()
6209     Remember "path", feature
6210     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6213     doc.ClearSelection2 True
6214     StartSketch "YZ", Nothing, 0.0#
6215     p = LocalPoint(0.0#, 0.0#, 0.0#)
6216     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6217     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6219     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6220     EndEntity
6221     Require segment, "Sketch entity creation failed"
6222     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6224     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6226     doc.SketchManager.InsertSketch True
6227     Set feature = NewestFeature()
6228     Remember "profile", feature
6229     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6232     doc.ClearSelection2 True
6233     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6235     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6236     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6238     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6240     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6241     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6250     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6253     doc.ClearSelection2 True
6254     StartSketch "XY", Nothing, 0.0#
6255     p = LocalPoint(0.0#, 0.0#, 0.0#)
6256     q = p
6257     p(0) = p(0) - 0.01#
6258     p(1) = p(1) - 0.01#
6259     q(0) = q(0) + 0.01#
6260     q(1) = q(1) + 0.01#
6261     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6262     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6264     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6265     EndEntity
6266     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6267     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6268     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6272     doc.SketchManager.InsertSketch True
6273     Set feature = NewestFeature()
6274     Remember "bottom", feature
6275     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6278     doc.ClearSelection2 True
6279     StartSketch "XY", Nothing, 0.03#
6280     p = LocalPoint(0.0#, 0.0#, 0.03#)
6281     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6282     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6284     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6285     EndEntity
6286     Require segment, "Sketch entity creation failed"
6287     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6289     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6291     doc.SketchManager.InsertSketch True
6292     Set feature = NewestFeature()
6293     Remember "top", feature
6294     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6297     doc.ClearSelection2 True
6298     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6300     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6301     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6303     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6305     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6306     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6315     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6318     doc.ClearSelection2 True
6319     StartSketch "XY", Nothing, 0.0#
6320     p = LocalPoint(0.0#, 0.0#, 0.0#)
6321     q = p
6322     p(0) = p(0) - 0.01#
6323     p(1) = p(1) - 0.01#
6324     q(0) = q(0) + 0.01#
6325     q(1) = q(1) + 0.01#
6326     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6327     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6329     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6330     EndEntity
6331     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6332     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6333     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6335     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6337     doc.SketchManager.InsertSketch True
6338     Set feature = NewestFeature()
6339     Remember "bottom", feature
6340     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6343     doc.ClearSelection2 True
6344     StartSketch "XY", Nothing, 0.04#
6345     p = LocalPoint(0.0#, 0.0#, 0.04#)
6346     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6347     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6349     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6350     EndEntity
6351     Require segment, "Sketch entity creation failed"
6352     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6354     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6356     doc.SketchManager.InsertSketch True
6357     Set feature = NewestFeature()
6358     Remember "top", feature
6359     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6362     doc.ClearSelection2 True
6363     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6365     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6366     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6368     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6370     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6371     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6380     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6383     doc.ClearSelection2 True
6384     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6386     Set feature = doc.FirstFeature()
6387     Remember "0", feature
6388     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6391     doc.ClearSelection2 True
6392     StartSketch "XY", Nothing, 0.0#
6393     p = LocalPoint(0.0#, 0.0#, 0.0#)
6394     q = p
6395     p(0) = p(0) - 0.01#
6396     p(1) = p(1) - 0.015#
6397     q(0) = q(0) + 0.01#
6398     q(1) = q(1) + 0.015#
6399     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6400     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6402     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6403     EndEntity
6404     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6405     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6406     Set widthDimension = lastDimension
6407     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6409     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6411     doc.SketchManager.InsertSketch True
6412     Set feature = NewestFeature()
6413     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6414     Set widthDimension = Nothing
6415     Remember "1", feature
6416     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6419     doc.ClearSelection2 True
6420     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6422     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6424     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6425     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6427     Set display = feature.GetFirstDisplayDimension()
6428     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6430     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6431     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6440     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6443     doc.ClearSelection2 True
6444     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6446     Set feature = doc.FirstFeature()
6447     Remember "0", feature
6448     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6451     doc.ClearSelection2 True
6452     StartSketch "XY", Nothing, 0.0#
6453     p = LocalPoint(0.0#, 0.0#, 0.0#)
6454     q = p
6455     p(0) = p(0) - 0.0125#
6456     p(1) = p(1) - 0.015#
6457     q(0) = q(0) + 0.0125#
6458     q(1) = q(1) + 0.015#
6459     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6460     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6462     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6463     EndEntity
6464     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6465     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6466     Set widthDimension = lastDimension
6467     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6469     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6471     doc.SketchManager.InsertSketch True
6472     Set feature = NewestFeature()
6473     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6474     Set widthDimension = Nothing
6475     Remember "1", feature
6476     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6479     doc.ClearSelection2 True
6480     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6482     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6484     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6485     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6487     Set display = feature.GetFirstDisplayDimension()
6488     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6490     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6491     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6498     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6501     doc.ClearSelection2 True
6502     StartSketch "XY", Nothing, 0.015#
6503     p = LocalPoint(0.0#, 0.0#, 0.015#)
6504     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6505     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6507     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6508     EndEntity
6509     Require segment, "Sketch entity creation failed"
6510     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6512     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6514     doc.SketchManager.InsertSketch True
6515     Set feature = NewestFeature()
6516     Remember "0", feature
6517     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6520     doc.ClearSelection2 True
6521     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6523     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6525     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6526     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6533     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6536     doc.ClearSelection2 True
6537     StartSketch "XY", Nothing, 0.02#
6538     p = LocalPoint(0.0#, 0.0#, 0.02#)
6539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6540     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6542     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6543     EndEntity
6544     Require segment, "Sketch entity creation failed"
6545     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6549     doc.SketchManager.InsertSketch True
6550     Set feature = NewestFeature()
6551     Remember "0", feature
6552     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6555     doc.ClearSelection2 True
6556     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6558     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6560     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6561     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6569     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6572     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6574     doc.SketchManager.Insert3DSketch True
6575     p = Array(0.0#, 0.0#, 0.0#)
6576     q = Array(0.02#, 0.0#, 0.0#)
6577     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6578     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6580     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6581     EndEntity
6582     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6584     segment.ConstructionGeometry = False
6585     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6586     p = Array(0.02#, 0.0#, 0.0#)
6587     q = Array(0.02#, 0.02#, 0.01#)
6588     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6589     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6591     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6592     EndEntity
6593     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6595     segment.ConstructionGeometry = False
6596     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6598     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6600     doc.SketchManager.Insert3DSketch True
6601     Set feature = NewestFeature()
6602     Remember "path", feature
6603     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6606     doc.ClearSelection2 True
6607     StartSketch "YZ", Nothing, 0.0#
6608     p = LocalPoint(0.0#, 0.0#, 0.0#)
6609     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6610     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6612     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6613     EndEntity
6614     Require segment, "Sketch entity creation failed"
6615     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6617     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6619     doc.SketchManager.InsertSketch True
6620     Set feature = NewestFeature()
6621     Remember "profile", feature
6622     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6625     doc.ClearSelection2 True
6626     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6628     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6629     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6631     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6633     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6634     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6642     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6645     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6647     doc.SketchManager.Insert3DSketch True
6648     p = Array(0.0#, 0.0#, 0.0#)
6649     q = Array(0.02#, 0.0#, 0.0#)
6650     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6651     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6653     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6654     EndEntity
6655     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6657     segment.ConstructionGeometry = False
6658     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6659     p = Array(0.02#, 0.0#, 0.0#)
6660     q = Array(0.02#, 0.02#, 0.015#)
6661     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6662     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6664     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6665     EndEntity
6666     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6668     segment.ConstructionGeometry = False
6669     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6671     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6673     doc.SketchManager.Insert3DSketch True
6674     Set feature = NewestFeature()
6675     Remember "path", feature
6676     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6679     doc.ClearSelection2 True
6680     StartSketch "YZ", Nothing, 0.0#
6681     p = LocalPoint(0.0#, 0.0#, 0.0#)
6682     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6683     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6685     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6686     EndEntity
6687     Require segment, "Sketch entity creation failed"
6688     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6690     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6692     doc.SketchManager.InsertSketch True
6693     Set feature = NewestFeature()
6694     Remember "profile", feature
6695     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6698     doc.ClearSelection2 True
6699     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6701     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6702     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6704     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6706     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6707     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6716     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6719     doc.ClearSelection2 True
6720     StartSketch "XY", Nothing, 0.0#
6721     p = LocalPoint(0.0#, 0.0#, 0.0#)
6722     q = p
6723     p(0) = p(0) - 0.01#
6724     p(1) = p(1) - 0.015#
6725     q(0) = q(0) + 0.01#
6726     q(1) = q(1) + 0.015#
6727     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6728     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6730     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6731     EndEntity
6732     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6733     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6734     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6736     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6738     doc.SketchManager.InsertSketch True
6739     Set feature = NewestFeature()
6740     Remember "0", feature
6741     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6744     doc.ClearSelection2 True
6745     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6747     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6749     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6750     Remember "1", feature
6751     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6754     doc.ClearSelection2 True
6755     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6757     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6759     doc.GraphicsRedraw2
6760     Set feature = lastFeature
6761     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6770     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6773     doc.ClearSelection2 True
6774     StartSketch "XY", Nothing, 0.0#
6775     p = LocalPoint(0.0#, 0.0#, 0.0#)
6776     q = p
6777     p(0) = p(0) - 0.01#
6778     p(1) = p(1) - 0.015#
6779     q(0) = q(0) + 0.01#
6780     q(1) = q(1) + 0.015#
6781     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6782     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6784     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6785     EndEntity
6786     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6787     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6788     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6790     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6792     doc.SketchManager.InsertSketch True
6793     Set feature = NewestFeature()
6794     Remember "0", feature
6795     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6798     doc.ClearSelection2 True
6799     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6801     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6803     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6804     Remember "1", feature
6805     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6808     doc.ClearSelection2 True
6809     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6811     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6813     doc.GraphicsRedraw2
6814     Set feature = lastFeature
6815     Remember "2", feature
6816     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6819     doc.ClearSelection2 True
6820     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6822     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6824     doc.GraphicsRedraw2
6825     Set feature = lastFeature
6826     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6836     doc.ClearSelection2 True
6837     StartSketch "XY", Nothing, 0.0#
6838     p = LocalPoint(0.0#, 0.0#, 0.0#)
6839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6840     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6842     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6843     EndEntity
6844     Require segment, "Sketch entity creation failed"
6845     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6849     doc.SketchManager.InsertSketch True
6850     Set feature = NewestFeature()
6851     Remember "0", feature
6852     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6855     doc.ClearSelection2 True
6856     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6858     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6860     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6861     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6869     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6872     doc.ClearSelection2 True
6873     StartSketch "XY", Nothing, 0.0#
6874     p = LocalPoint(0.0#, 0.0#, 0.0#)
6875     q = LocalPoint(0.1#, 0.06#, 0.0#)
6876     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6877     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6879     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6880     EndEntity
6881     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6882     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6883     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6885     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6887     doc.SketchManager.InsertSketch True
6888     Set feature = NewestFeature()
6889     Remember "0", feature
6890     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6893     doc.ClearSelection2 True
6894     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6895     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6903     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6906     doc.ClearSelection2 True
6907     StartSketch "XY", Nothing, 0.0#
6908     p = LocalPoint(0.0#, 0.0#, 0.0#)
6909     q = LocalPoint(0.1#, 0.06#, 0.0#)
6910     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6911     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6913     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6914     EndEntity
6915     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6916     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6917     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6919     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6921     doc.SketchManager.InsertSketch True
6922     Set feature = NewestFeature()
6923     Remember "0", feature
6924     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6927     doc.ClearSelection2 True
6928     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6929     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6938     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6941     doc.ClearSelection2 True
6942     StartSketch "XY", Nothing, 0.0#
6943     p = LocalPoint(0.0#, 0.0#, 0.0#)
6944     q = LocalPoint(0.1#, 0.06#, 0.0#)
6945     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6946     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6948     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6949     EndEntity
6950     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6951     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6952     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6956     doc.SketchManager.InsertSketch True
6957     Set feature = NewestFeature()
6958     Remember "0", feature
6959     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6962     doc.ClearSelection2 True
6963     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6964     Remember "1", feature
6965     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6968     doc.ClearSelection2 True
6969     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6970     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6971     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6980     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6983     doc.ClearSelection2 True
6984     StartSketch "XY", Nothing, 0.0#
6985     p = LocalPoint(0.0#, 0.0#, 0.0#)
6986     q = LocalPoint(0.1#, 0.06#, 0.0#)
6987     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6988     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6990     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6991     EndEntity
6992     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6993     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6994     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6996     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6998     doc.SketchManager.InsertSketch True
6999     Set feature = NewestFeature()
7000     Remember "0", feature
7001     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7004     doc.ClearSelection2 True
7005     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7006     Remember "1", feature
7007     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7010     doc.ClearSelection2 True
7011     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7012     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7013     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7022     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7025     doc.ClearSelection2 True
7026     StartSketch "XY", Nothing, 0.0#
7027     p = LocalPoint(0.0#, 0.0#, 0.0#)
7028     q = LocalPoint(0.1#, 0.06#, 0.0#)
7029     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7030     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7032     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7033     EndEntity
7034     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7035     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7036     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7038     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7040     doc.SketchManager.InsertSketch True
7041     Set feature = NewestFeature()
7042     Remember "0", feature
7043     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7046     doc.ClearSelection2 True
7047     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7048     Remember "1", feature
7049     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7050     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7052     doc.ClearSelection2 True
7053     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7054     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7055     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7064     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7067     doc.ClearSelection2 True
7068     StartSketch "XY", Nothing, 0.0#
7069     p = LocalPoint(0.0#, 0.0#, 0.0#)
7070     q = LocalPoint(0.1#, 0.06#, 0.0#)
7071     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7072     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7074     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7075     EndEntity
7076     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7077     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7078     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7080     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7082     doc.SketchManager.InsertSketch True
7083     Set feature = NewestFeature()
7084     Remember "0", feature
7085     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7088     doc.ClearSelection2 True
7089     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7090     Remember "1", feature
7091     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7094     doc.ClearSelection2 True
7095     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7096     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7097     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7106     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7109     doc.ClearSelection2 True
7110     StartSketch "XY", Nothing, 0.0#
7111     p = LocalPoint(0.0#, 0.0#, 0.0#)
7112     q = LocalPoint(0.1#, 0.06#, 0.0#)
7113     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7114     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7116     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7117     EndEntity
7118     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7119     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7120     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7122     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7124     doc.SketchManager.InsertSketch True
7125     Set feature = NewestFeature()
7126     Remember "0", feature
7127     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7130     doc.ClearSelection2 True
7131     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7132     Remember "1", feature
7133     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7136     doc.ClearSelection2 True
7137     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7138     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7139     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7149     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7152     doc.ClearSelection2 True
7153     StartSketch "XY", Nothing, 0.0#
7154     p = LocalPoint(0.0#, 0.0#, 0.0#)
7155     q = LocalPoint(0.1#, 0.06#, 0.0#)
7156     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7157     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7159     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7160     EndEntity
7161     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7162     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7163     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7167     doc.SketchManager.InsertSketch True
7168     Set feature = NewestFeature()
7169     Remember "0", feature
7170     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7175     Remember "1", feature
7176     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7179     doc.ClearSelection2 True
7180     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7181     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7182     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7183     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7193     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7196     doc.ClearSelection2 True
7197     StartSketch "XY", Nothing, 0.0#
7198     p = LocalPoint(0.0#, 0.0#, 0.0#)
7199     q = LocalPoint(0.1#, 0.06#, 0.0#)
7200     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7201     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7203     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7204     EndEntity
7205     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7206     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7207     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7209     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7211     doc.SketchManager.InsertSketch True
7212     Set feature = NewestFeature()
7213     Remember "0", feature
7214     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7217     doc.ClearSelection2 True
7218     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7219     Remember "1", feature
7220     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7223     doc.ClearSelection2 True
7224     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7225     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7226     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7227     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7236     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7239     doc.ClearSelection2 True
7240     StartSketch "XY", Nothing, 0.0#
7241     p = LocalPoint(0.0#, 0.0#, 0.0#)
7242     q = LocalPoint(0.1#, 0.06#, 0.0#)
7243     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7244     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7246     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7247     EndEntity
7248     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7249     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7250     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7252     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7254     doc.SketchManager.InsertSketch True
7255     Set feature = NewestFeature()
7256     Remember "0", feature
7257     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7260     doc.ClearSelection2 True
7261     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7262     Remember "1", feature
7263     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7266     doc.ClearSelection2 True
7267     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7268     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7269     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7282     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7285     doc.ClearSelection2 True
7286     StartSketch "XY", Nothing, 0.0#
7287     p = LocalPoint(0.0#, 0.0#, 0.0#)
7288     q = LocalPoint(0.1#, 0.06#, 0.0#)
7289     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7290     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7292     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7293     EndEntity
7294     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7295     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7296     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7298     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7300     doc.SketchManager.InsertSketch True
7301     Set feature = NewestFeature()
7302     Remember "0", feature
7303     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7306     doc.ClearSelection2 True
7307     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7308     Remember "1", feature
7309     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
7313     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7314     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7315     Set flangeEdges(0) = segment
7316     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7317     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7318     Set flangeEdges(1) = segment
7319     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7320     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7321     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7322     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7331     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7334     doc.ClearSelection2 True
7335     StartSketch "XY", Nothing, 0.0#
7336     p = LocalPoint(0.0#, 0.0#, 0.0#)
7337     q = LocalPoint(0.1#, 0.06#, 0.0#)
7338     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7339     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7341     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7342     EndEntity
7343     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7344     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7345     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7349     doc.SketchManager.InsertSketch True
7350     Set feature = NewestFeature()
7351     Remember "0", feature
7352     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7355     doc.ClearSelection2 True
7356     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7357     Remember "1", feature
7358     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7361     doc.ClearSelection2 True
7362     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7363     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7364     Set flangeEdges(0) = segment
7365     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7366     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7367     Set flangeEdges(1) = segment
7368     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7369     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7370     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7371     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7380     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7383     doc.ClearSelection2 True
7384     StartSketch "XY", Nothing, 0.0#
7385     p = LocalPoint(0.0#, 0.0#, 0.0#)
7386     q = LocalPoint(0.1#, 0.06#, 0.0#)
7387     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7388     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7390     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7391     EndEntity
7392     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7393     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7394     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7398     doc.SketchManager.InsertSketch True
7399     Set feature = NewestFeature()
7400     Remember "0", feature
7401     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7404     doc.ClearSelection2 True
7405     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7406     Remember "1", feature
7407     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7410     doc.ClearSelection2 True
7411     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7412     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7413     Set flangeEdges(0) = segment
7414     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7415     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7416     Set flangeEdges(1) = segment
7417     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7418     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7419     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7420     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7429     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7432     doc.ClearSelection2 True
7433     StartSketch "XY", Nothing, 0.0#
7434     p = LocalPoint(0.0#, 0.0#, 0.0#)
7435     q = LocalPoint(0.1#, 0.06#, 0.0#)
7436     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7437     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7439     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7440     EndEntity
7441     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7442     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7443     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7445     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7447     doc.SketchManager.InsertSketch True
7448     Set feature = NewestFeature()
7449     Remember "0", feature
7450     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7453     doc.ClearSelection2 True
7454     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7455     Remember "1", feature
7456     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7459     doc.ClearSelection2 True
7460     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7461     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7462     Set flangeEdges(0) = segment
7463     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7464     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7465     Set flangeEdges(1) = segment
7466     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7467     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7468     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7469     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7478     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7481     doc.ClearSelection2 True
7482     StartSketch "XY", Nothing, 0.0#
7483     p = LocalPoint(0.0#, 0.0#, 0.0#)
7484     q = LocalPoint(0.1#, 0.06#, 0.0#)
7485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7486     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7488     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7489     EndEntity
7490     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7491     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7492     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7496     doc.SketchManager.InsertSketch True
7497     Set feature = NewestFeature()
7498     Remember "0", feature
7499     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7502     doc.ClearSelection2 True
7503     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7504     Remember "1", feature
7505     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7508     doc.ClearSelection2 True
7509     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7510     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7511     Set flangeEdges(0) = segment
7512     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7513     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7514     Set flangeEdges(1) = segment
7515     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7516     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7517     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7518     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7527     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7530     doc.ClearSelection2 True
7531     StartSketch "XY", Nothing, 0.0#
7532     p = LocalPoint(0.0#, 0.0#, 0.0#)
7533     q = LocalPoint(0.1#, 0.06#, 0.0#)
7534     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7535     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7537     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7538     EndEntity
7539     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7540     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7541     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7543     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7545     doc.SketchManager.InsertSketch True
7546     Set feature = NewestFeature()
7547     Remember "0", feature
7548     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7549     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7551     doc.ClearSelection2 True
7552     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7553     Remember "1", feature
7554     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7557     doc.ClearSelection2 True
7558     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7559     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7560     Set flangeEdges(0) = segment
7561     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7562     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7563     Set flangeEdges(1) = segment
7564     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7565     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7566     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7567     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7576     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7579     doc.ClearSelection2 True
7580     StartSketch "XY", Nothing, 0.0#
7581     p = LocalPoint(0.0#, 0.0#, 0.0#)
7582     q = LocalPoint(0.1#, 0.06#, 0.0#)
7583     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7584     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7586     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7587     EndEntity
7588     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7589     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7590     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7592     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7594     doc.SketchManager.InsertSketch True
7595     Set feature = NewestFeature()
7596     Remember "0", feature
7597     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7600     doc.ClearSelection2 True
7601     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7602     Remember "1", feature
7603     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7606     doc.ClearSelection2 True
7607     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7608     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7609     Remember "2", feature
7610     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7613     doc.ClearSelection2 True
7614     p = Array(0.05#, 0.06#, 0.022#)
7615     p(2) = FlangeTop(p(2), 2, 1)
7616     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
7617     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7626     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7629     doc.ClearSelection2 True
7630     StartSketch "XY", Nothing, 0.0#
7631     p = LocalPoint(0.0#, 0.0#, 0.0#)
7632     q = LocalPoint(0.1#, 0.06#, 0.0#)
7633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7634     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7636     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7637     EndEntity
7638     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7639     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7640     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7644     doc.SketchManager.InsertSketch True
7645     Set feature = NewestFeature()
7646     Remember "0", feature
7647     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7650     doc.ClearSelection2 True
7651     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7652     Remember "1", feature
7653     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7656     doc.ClearSelection2 True
7657     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7658     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7659     Remember "2", feature
7660     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7663     doc.ClearSelection2 True
7664     p = Array(0.05#, 0.06#, 0.022#)
7665     p(2) = FlangeTop(p(2), 2, 1)
7666     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
7667     Remember "3", feature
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
7688     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7691     doc.ClearSelection2 True
7692     StartSketch "XY", Nothing, 0.0#
7693     p = LocalPoint(0.0#, 0.0#, 0.0#)
7694     q = LocalPoint(0.1#, 0.06#, 0.0#)
7695     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7696     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7698     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7699     EndEntity
7700     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7701     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7702     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7704     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7706     doc.SketchManager.InsertSketch True
7707     Set feature = NewestFeature()
7708     Remember "0", feature
7709     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7712     doc.ClearSelection2 True
7713     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7714     Remember "1", feature
7715     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7718     doc.ClearSelection2 True
7719     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7720     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7721     Remember "2", feature
7722     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7725     doc.ClearSelection2 True
7726     p = Array(0.05#, 0.06#, 0.022#)
7727     p(2) = FlangeTop(p(2), 2, 1)
7728     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
7729     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7738     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7741     doc.ClearSelection2 True
7742     StartSketch "XY", Nothing, 0.0#
7743     p = LocalPoint(0.0#, 0.0#, 0.0#)
7744     q = LocalPoint(0.1#, 0.06#, 0.0#)
7745     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7746     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7748     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7749     EndEntity
7750     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7751     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7752     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7754     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7756     doc.SketchManager.InsertSketch True
7757     Set feature = NewestFeature()
7758     Remember "0", feature
7759     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7762     doc.ClearSelection2 True
7763     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7764     Remember "1", feature
7765     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7768     doc.ClearSelection2 True
7769     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7770     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7771     Remember "2", feature
7772     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7775     doc.ClearSelection2 True
7776     p = Array(0.05#, 0.06#, 0.022#)
7777     p(2) = FlangeTop(p(2), 2, 1)
7778     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
7779     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7788     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7791     doc.ClearSelection2 True
7792     StartSketch "XY", Nothing, 0.0#
7793     p = LocalPoint(0.0#, 0.0#, 0.0#)
7794     q = LocalPoint(0.1#, 0.06#, 0.0#)
7795     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7796     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7798     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7799     EndEntity
7800     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7801     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7802     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7804     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7806     doc.SketchManager.InsertSketch True
7807     Set feature = NewestFeature()
7808     Remember "0", feature
7809     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7812     doc.ClearSelection2 True
7813     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7814     Remember "1", feature
7815     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7818     doc.ClearSelection2 True
7819     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7820     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7821     Set flangeEdges(0) = segment
7822     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7823     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7824     Set flangeEdges(1) = segment
7825     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7826     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7827     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7828     Remember "2", feature
7829     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7832     doc.ClearSelection2 True
7833     Set feature = FoldedFlatPattern()
7834     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7843     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7846     doc.ClearSelection2 True
7847     StartSketch "XY", Nothing, 0.0#
7848     p = LocalPoint(0.0#, 0.0#, 0.0#)
7849     q = LocalPoint(0.1#, 0.06#, 0.0#)
7850     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7851     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7853     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7854     EndEntity
7855     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7856     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7857     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7859     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7861     doc.SketchManager.InsertSketch True
7862     Set feature = NewestFeature()
7863     Remember "0", feature
7864     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7867     doc.ClearSelection2 True
7868     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7869     Remember "1", feature
7870     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7873     doc.ClearSelection2 True
7874     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7875     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7876     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7885     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7888     doc.ClearSelection2 True
7889     StartSketch "XY", Nothing, 0.0#
7890     p = LocalPoint(0.0#, 0.0#, 0.0#)
7891     q = LocalPoint(0.1#, 0.06#, 0.0#)
7892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7893     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7895     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7896     EndEntity
7897     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7898     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7899     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7903     doc.SketchManager.InsertSketch True
7904     Set feature = NewestFeature()
7905     Remember "0", feature
7906     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7909     doc.ClearSelection2 True
7910     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7911     Remember "1", feature
7912     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7915     doc.ClearSelection2 True
7916     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7917     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7918     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7927     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7930     doc.ClearSelection2 True
7931     StartSketch "XY", Nothing, 0.0#
7932     p = LocalPoint(0.0#, 0.0#, 0.0#)
7933     q = LocalPoint(0.1#, 0.06#, 0.0#)
7934     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7935     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7937     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7938     EndEntity
7939     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7940     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7941     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7943     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7945     doc.SketchManager.InsertSketch True
7946     Set feature = NewestFeature()
7947     Remember "0", feature
7948     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7951     doc.ClearSelection2 True
7952     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7953     Remember "1", feature
7954     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7957     doc.ClearSelection2 True
7958     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7959     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7960     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7969     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7972     doc.ClearSelection2 True
7973     StartSketch "XY", Nothing, 0.0#
7974     p = LocalPoint(0.0#, 0.0#, 0.0#)
7975     q = LocalPoint(0.1#, 0.06#, 0.0#)
7976     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7977     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7979     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7980     EndEntity
7981     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7982     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7983     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7985     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7987     doc.SketchManager.InsertSketch True
7988     Set feature = NewestFeature()
7989     Remember "0", feature
7990     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7993     doc.ClearSelection2 True
7994     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7995     Remember "1", feature
7996     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7999     doc.ClearSelection2 True
8000     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8001     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8002     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8010     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8013     doc.ClearSelection2 True
8014     StartSketch "XY", Nothing, 0.0#
8015     p = LocalPoint(0.0#, 0.0#, 0.0#)
8016     q = LocalPoint(0.1#, 0.06#, 0.0#)
8017     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8018     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8020     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8021     EndEntity
8022     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8023     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8024     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8026     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8028     doc.SketchManager.InsertSketch True
8029     Set feature = NewestFeature()
8030     Remember "0", feature
8031     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8034     doc.ClearSelection2 True
8035     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8036     Remember "1", feature
8037     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8040     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8042     doc.ClearSelection2 True
8043     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8044     Set feature = BreakCornerFeature(0.003#)
8045     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8053     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     StartSketch "XY", Nothing, 0.0#
8058     p = LocalPoint(0.0#, 0.0#, 0.0#)
8059     q = LocalPoint(0.1#, 0.06#, 0.0#)
8060     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8061     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8063     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8064     EndEntity
8065     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8066     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8067     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8069     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8071     doc.SketchManager.InsertSketch True
8072     Set feature = NewestFeature()
8073     Remember "0", feature
8074     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8077     doc.ClearSelection2 True
8078     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8079     Remember "1", feature
8080     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8085     doc.ClearSelection2 True
8086     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8087     Set feature = BreakCornerFeature(0.005#)
8088     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8099     doc.ClearSelection2 True
8100     StartSketch "XY", Nothing, 0.0#
8101     p = LocalPoint(0.0#, 0.0#, 0.0#)
8102     q = LocalPoint(0.1#, 0.06#, 0.0#)
8103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8104     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8106     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8107     EndEntity
8108     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8109     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8110     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8112     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8114     doc.SketchManager.InsertSketch True
8115     Set feature = NewestFeature()
8116     Remember "0", feature
8117     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8120     doc.ClearSelection2 True
8121     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8122     Remember "1", feature
8123     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8126     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8128     doc.ClearSelection2 True
8129     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8130     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8131     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8132     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8133     Set feature = BreakCornerFeature(0.003#)
8134     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8143     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8146     doc.ClearSelection2 True
8147     StartSketch "XY", Nothing, 0.0#
8148     p = LocalPoint(0.0#, 0.0#, 0.0#)
8149     q = LocalPoint(0.1#, 0.06#, 0.0#)
8150     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8151     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8153     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8154     EndEntity
8155     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8156     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8157     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8161     doc.SketchManager.InsertSketch True
8162     Set feature = NewestFeature()
8163     Remember "0", feature
8164     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8167     doc.ClearSelection2 True
8168     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8169     Remember "1", feature
8170     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8173     doc.ClearSelection2 True
8174     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8175     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8177     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8178     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8189     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8192     doc.ClearSelection2 True
8193     StartSketch "XY", Nothing, 0.0#
8194     p = LocalPoint(0.0#, 0.0#, 0.0#)
8195     q = LocalPoint(0.1#, 0.06#, 0.0#)
8196     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8197     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8199     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8200     EndEntity
8201     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8202     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8203     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8207     doc.SketchManager.InsertSketch True
8208     Set feature = NewestFeature()
8209     Remember "0", feature
8210     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8213     doc.ClearSelection2 True
8214     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8215     Remember "1", feature
8216     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8219     doc.ClearSelection2 True
8220     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8221     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8223     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8224     Remember "hole", feature
8225     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8228     doc.ClearSelection2 True
8229     Set axis1 = WorldAxis(1, 0, 0)
8230     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8234     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8236     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8237     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8239     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8241     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8242     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8253     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8256     doc.ClearSelection2 True
8257     StartSketch "XY", Nothing, 0.0#
8258     p = LocalPoint(0.0#, 0.0#, 0.0#)
8259     q = LocalPoint(0.1#, 0.06#, 0.0#)
8260     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8261     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8263     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8264     EndEntity
8265     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8266     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8267     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8271     doc.SketchManager.InsertSketch True
8272     Set feature = NewestFeature()
8273     Remember "0", feature
8274     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8277     doc.ClearSelection2 True
8278     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8279     Remember "1", feature
8280     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8283     doc.ClearSelection2 True
8284     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8285     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8287     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8288     Remember "hole", feature
8289     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8292     doc.ClearSelection2 True
8293     Set axis1 = WorldAxis(1, 0, 0)
8294     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8296     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8298     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8300     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8301     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8303     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8305     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8306     Remember "pattern", feature
8307     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8310     doc.ClearSelection2 True
8311     Set feature = ReferencePlane("YZ", 0.05#)
8312     Remember "4", feature
8313     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8316     doc.ClearSelection2 True
8317     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8321     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8322     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8324     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8325     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8327     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8329     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8330     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8341     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8344     doc.ClearSelection2 True
8345     StartSketch "XY", Nothing, 0.0#
8346     p = LocalPoint(0.0#, 0.0#, 0.0#)
8347     q = LocalPoint(0.1#, 0.06#, 0.0#)
8348     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8349     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8351     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8352     EndEntity
8353     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8354     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8355     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8359     doc.SketchManager.InsertSketch True
8360     Set feature = NewestFeature()
8361     Remember "0", feature
8362     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8365     doc.ClearSelection2 True
8366     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8367     Remember "1", feature
8368     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8371     doc.ClearSelection2 True
8372     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8373     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8375     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8376     Remember "hole", feature
8377     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8380     doc.ClearSelection2 True
8381     Set axis1 = WorldAxis(1, 0, 0)
8382     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8386     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8388     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8389     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8391     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8393     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8394     Remember "pattern", feature
8395     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8398     doc.ClearSelection2 True
8399     Set feature = ReferencePlane("YZ", 0.05#)
8400     Remember "4", feature
8401     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8404     doc.ClearSelection2 True
8405     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8407     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8409     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8410     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8412     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8413     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8415     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8417     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8418     Remember "5", feature
8419     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8422     doc.ClearSelection2 True
8423     Set feature = FoldedFlatPattern()
8424     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8430     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8433     doc.ClearSelection2 True
8434     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8435     Set feature = InsertComponent("P01a", "block", transform, True)
8436     Remember "0", feature
8437     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8440     doc.ClearSelection2 True
8441     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8442     Set feature = InsertComponent("P02a", "ring", transform, False)
8443     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8449     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8452     doc.ClearSelection2 True
8453     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8454     Set feature = InsertComponent("P01a", "block", transform, True)
8455     Remember "0", feature
8456     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8459     doc.ClearSelection2 True
8460     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8461     Set feature = InsertComponent("P02a", "ring", transform, False)
8462     Remember "1", feature
8463     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8466     doc.ClearSelection2 True
8467     Set feature = components("block")
8468     Ground feature, False
8469     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8475     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8478     doc.ClearSelection2 True
8479     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8480     Set feature = InsertComponent("P01a", "block", transform, True)
8481     Remember "0", feature
8482     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8485     doc.ClearSelection2 True
8486     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8487     Set feature = InsertComponent("P02a", "ring", transform, False)
8488     Remember "1", feature
8489     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8492     doc.ClearSelection2 True
8493     Set feature = components("ring")
8494     Ground feature, True
8495     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8501     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8504     doc.ClearSelection2 True
8505     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8506     Set feature = InsertComponent("P01a", "block", transform, True)
8507     Remember "0", feature
8508     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8511     doc.ClearSelection2 True
8512     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8513     Set feature = InsertComponent("P02a", "ring", transform, False)
8514     Remember "1", feature
8515     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8518     doc.ClearSelection2 True
8519     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8521     feature.Visible = 0
8522     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8528     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8531     doc.ClearSelection2 True
8532     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8533     Set feature = InsertComponent("P01a", "block", transform, True)
8534     Remember "0", feature
8535     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8538     doc.ClearSelection2 True
8539     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8540     Set feature = InsertComponent("P02a", "ring", transform, False)
8541     Remember "1", feature
8542     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8545     doc.ClearSelection2 True
8546     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8548     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8549     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8555     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8558     doc.ClearSelection2 True
8559     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8560     Set feature = InsertComponent("P01a", "block", transform, True)
8561     Remember "0", feature
8562     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8565     doc.ClearSelection2 True
8566     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8567     Set feature = InsertComponent("P02a", "ring", transform, False)
8568     Remember "1", feature
8569     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8572     doc.ClearSelection2 True
8573     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8575     doc.ClearSelection2 True
8576     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8577     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8578     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8579     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8585     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8588     doc.ClearSelection2 True
8589     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8590     Set feature = InsertComponent("P01a", "block", transform, True)
8591     Remember "0", feature
8592     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8595     doc.ClearSelection2 True
8596     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8597     Set feature = InsertComponent("P02a", "ring", transform, False)
8598     Remember "1", feature
8599     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8602     doc.ClearSelection2 True
8603     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8605     doc.ClearSelection2 True
8606     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8607     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8608     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8609     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8615     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8618     doc.ClearSelection2 True
8619     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8620     Set feature = InsertComponent("P01a", "block", transform, True)
8621     Remember "0", feature
8622     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8625     doc.ClearSelection2 True
8626     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8627     Set feature = InsertComponent("P02a", "ring", transform, False)
8628     Remember "1", feature
8629     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8632     doc.ClearSelection2 True
8633     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8635     doc.ClearSelection2 True
8636     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8637     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8638     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8639     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8645     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8648     doc.ClearSelection2 True
8649     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8650     Set feature = InsertComponent("P01a", "block", transform, True)
8651     Remember "0", feature
8652     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8655     doc.ClearSelection2 True
8656     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8657     Set feature = InsertComponent("P02a", "ring", transform, False)
8658     Remember "1", feature
8659     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8662     doc.ClearSelection2 True
8663     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8665     doc.ClearSelection2 True
8666     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8667     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8668     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8669     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8675     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8678     doc.ClearSelection2 True
8679     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8680     Set feature = InsertComponent("P01a", "block", transform, True)
8681     Remember "0", feature
8682     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8685     doc.ClearSelection2 True
8686     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8687     Set feature = InsertComponent("P02a", "ring", transform, False)
8688     Remember "1", feature
8689     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8692     doc.ClearSelection2 True
8693     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8695     doc.ClearSelection2 True
8696     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8697     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8698     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8699     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8705     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8708     doc.ClearSelection2 True
8709     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8710     Set feature = InsertComponent("P01a", "block", transform, True)
8711     Remember "0", feature
8712     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8715     doc.ClearSelection2 True
8716     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8717     Set feature = InsertComponent("P02a", "ring", transform, False)
8718     Remember "1", feature
8719     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8722     doc.ClearSelection2 True
8723     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8725     doc.ClearSelection2 True
8726     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8727     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8728     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8729     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8735     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8738     doc.ClearSelection2 True
8739     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8740     Set feature = InsertComponent("P03a", "P03a", transform, True)
8741     Remember "0", feature
8742     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8745     doc.ClearSelection2 True
8746     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8747     Set feature = InsertComponent("P16a", "P16a", transform, False)
8748     Remember "1", feature
8749     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8752     doc.ClearSelection2 True
8753     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8755     doc.ClearSelection2 True
8756     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8757     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8758     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8759     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
8762     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8763     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8764     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8765     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8771     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8774     doc.ClearSelection2 True
8775     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8776     Set feature = InsertComponent("P03a", "P03a", transform, True)
8777     Remember "0", feature
8778     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8781     doc.ClearSelection2 True
8782     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8783     Set feature = InsertComponent("P16a", "P16a", transform, False)
8784     Remember "1", feature
8785     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8788     doc.ClearSelection2 True
8789     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8791     doc.ClearSelection2 True
8792     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8793     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8794     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8795     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8797     doc.ClearSelection2 True
8798     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8799     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8800     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8801     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
    Dim tangentTry As Long
    Dim tangentAlign As Long
    Dim tangentLog As String
    Dim tangentText As String
    Dim tangentOk As Boolean
    Dim tangentRadius As Double
8813     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8816     doc.ClearSelection2 True
8817     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8818     Set feature = InsertComponent("P01a", "P01a", transform, True)
8819     Remember "0", feature
8820     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8823     doc.ClearSelection2 True
8824     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8825     Set feature = InsertComponent("P16a", "P16a", transform, False)
8826     Remember "1", feature
8827     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8830     doc.ClearSelection2 True
8831     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8832     tangentTry = 0
8833     tangentAlign = 1
8834     tangentLog = ""
8835     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8837         doc.ClearSelection2 True
8838         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8839         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8840         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8841         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8842         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8843         If tangentOk Then Exit Do
8844         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8845         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8847         doc.EditUndo2 1
8848         tangentAlign = 1 - tangentAlign
8849         tangentTry = tangentTry + 1
    Loop
8851     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8852     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8853     Remember "2", feature
End Sub

Private Sub Build88()
    Dim feature As Object
    Dim transform As Variant
    Dim tangentTry As Long
    Dim tangentAlign As Long
    Dim tangentLog As String
    Dim tangentText As String
    Dim tangentOk As Boolean
    Dim tangentRadius As Double
8865     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8868     doc.ClearSelection2 True
8869     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8870     Set feature = InsertComponent("P01a", "P01a", transform, True)
8871     Remember "0", feature
8872     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8875     doc.ClearSelection2 True
8876     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8877     Set feature = InsertComponent("P16a", "P16a", transform, False)
8878     Remember "1", feature
8879     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8882     doc.ClearSelection2 True
8883     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8884     tangentTry = 0
8885     tangentAlign = 0
8886     tangentLog = ""
8887     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8889         doc.ClearSelection2 True
8890         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8891         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8892         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8893         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8894         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8895         If tangentOk Then Exit Do
8896         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8897         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8899         doc.EditUndo2 1
8900         tangentAlign = 1 - tangentAlign
8901         tangentTry = tangentTry + 1
    Loop
8903     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8904     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8905     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8914     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8917     doc.ClearSelection2 True
8918     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8919     Set feature = InsertComponent("P01a", "block", transform, True)
8920     Remember "0", feature
8921     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8924     doc.ClearSelection2 True
8925     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8926     Set feature = InsertComponent("P02a", "ring", transform, False)
8927     Remember "1", feature
8928     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8931     doc.ClearSelection2 True
8932     Set axis1 = WorldAxis(1, 0, 0)
8933     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8935     doc.ClearSelection2 True
8936     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8938     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8940     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8942     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8944     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8946     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8948     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8949     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8958     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8961     doc.ClearSelection2 True
8962     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8963     Set feature = InsertComponent("P01a", "block", transform, True)
8964     Remember "0", feature
8965     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8968     doc.ClearSelection2 True
8969     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8970     Set feature = InsertComponent("P02a", "ring", transform, False)
8971     Remember "1", feature
8972     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8975     doc.ClearSelection2 True
8976     Set axis1 = WorldAxis(1, 0, 0)
8977     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8979     doc.ClearSelection2 True
8980     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8982     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8984     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8986     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8988     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8990     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8992     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8993     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8999     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9002     doc.ClearSelection2 True
9003     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9004     Set feature = InsertComponent("P01a", "block", transform, True)
9005     Remember "0", feature
9006     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9009     doc.ClearSelection2 True
9010     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9011     Set feature = InsertComponent("P02a", "ring", transform, False)
9012     Remember "1", feature
9013     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9016     doc.ClearSelection2 True
9017     AddConfigurationState "second", Array("ring"), "master"
9018     Set feature = lastFeature
9019     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9025     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9028     doc.ClearSelection2 True
9029     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9030     Set feature = InsertComponent("P01a", "block", transform, True)
9031     Remember "0", feature
9032     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9037     Set feature = InsertComponent("P02a", "ring", transform, False)
9038     Remember "1", feature
9039     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9042     doc.ClearSelection2 True
9043     AddConfigurationState "second", Array("ring"), "second"
9044     Set feature = lastFeature
9045     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9051     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9054     doc.ClearSelection2 True
9055     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9056     Set feature = InsertComponent("P01a", "block", transform, True)
9057     Remember "0", feature
9058     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9061     doc.ClearSelection2 True
9062     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9063     Set feature = InsertComponent("P02a", "ring", transform, False)
9064     Remember "1", feature
9065     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9068     doc.ClearSelection2 True
9069     AddDisplayStateState "View1", Array("ring"), "Default"
9070     Set feature = lastFeature
9071     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9077     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9080     doc.ClearSelection2 True
9081     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9082     Set feature = InsertComponent("P01a", "block", transform, True)
9083     Remember "0", feature
9084     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9085     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9087     doc.ClearSelection2 True
9088     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9089     Set feature = InsertComponent("P02a", "ring", transform, False)
9090     Remember "1", feature
9091     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9094     doc.ClearSelection2 True
9095     AddDisplayStateState "View1", Array("ring"), "View1"
9096     Set feature = lastFeature
9097     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9104     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9107     doc.ClearSelection2 True
9108     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9109     Set feature = InsertComponent("P01a", "block", transform, True)
9110     Remember "0", feature
9111     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9114     doc.ClearSelection2 True
9115     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9116     Set feature = InsertComponent("P02a", "ring", transform, False)
9117     Remember "1", feature
9118     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9121     doc.ClearSelection2 True
9122     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9124     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9126     doc.GraphicsRedraw2
9127     Set feature = lastFeature
9128     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9135     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9138     doc.ClearSelection2 True
9139     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9140     Set feature = InsertComponent("P01a", "block", transform, True)
9141     Remember "0", feature
9142     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9145     doc.ClearSelection2 True
9146     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9147     Set feature = InsertComponent("P02a", "ring", transform, False)
9148     Remember "1", feature
9149     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9152     doc.ClearSelection2 True
9153     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9155     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9157     doc.GraphicsRedraw2
9158     Set feature = lastFeature
9159     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9166     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9169     doc.ClearSelection2 True
9170     StartSketch "XZ", Nothing, 0.0#
9171     p = LocalPoint(0.0#, 0.0#, 0.0#)
9172     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9173     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9175     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9176     EndEntity
9177     Require segment, "Sketch entity creation failed"
9178     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9182     doc.SketchManager.InsertSketch True
9183     Set feature = NewestFeature()
9184     Remember "axis_circle", feature
9185     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9188     doc.ClearSelection2 True
9189     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9190     Remember "curve", feature
9191     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9194     doc.ClearSelection2 True
9195     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9196     Remember "profile_plane", feature
9197     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9200     doc.ClearSelection2 True
9201     StartSketchOnFeature Ref("profile_plane")
9202     p = LocalPoint(0.01#, 0.0#, 0.0#)
9203     ProfileCentre p
9204     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9205     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9207     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9208     EndEntity
9209     Require segment, "Sketch entity creation failed"
9210     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9211     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9213     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9215     doc.SketchManager.InsertSketch True
9216     Set feature = NewestFeature()
9217     Remember "profile", feature
9218     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9221     doc.ClearSelection2 True
9222     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9224     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9225     Set feature = Ref("curve")
9226     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9228     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9229     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9236     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9239     doc.ClearSelection2 True
9240     StartSketch "XZ", Nothing, 0.0#
9241     p = LocalPoint(0.0#, 0.0#, 0.0#)
9242     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9243     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9245     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9246     EndEntity
9247     Require segment, "Sketch entity creation failed"
9248     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9250     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9252     doc.SketchManager.InsertSketch True
9253     Set feature = NewestFeature()
9254     Remember "axis_circle", feature
9255     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9258     doc.ClearSelection2 True
9259     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9260     Remember "curve", feature
9261     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9264     doc.ClearSelection2 True
9265     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9266     Remember "profile_plane", feature
9267     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9270     doc.ClearSelection2 True
9271     StartSketchOnFeature Ref("profile_plane")
9272     p = LocalPoint(0.01#, 0.0#, 0.0#)
9273     ProfileCentre p
9274     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9275     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9277     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9278     EndEntity
9279     Require segment, "Sketch entity creation failed"
9280     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9281     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9283     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9285     doc.SketchManager.InsertSketch True
9286     Set feature = NewestFeature()
9287     Remember "profile", feature
9288     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9291     doc.ClearSelection2 True
9292     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9294     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9295     Set feature = Ref("curve")
9296     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9298     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9299     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9306     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9309     doc.ClearSelection2 True
9310     StartSketch "XZ", Nothing, 0.0#
9311     p = LocalPoint(0.0#, 0.0#, 0.0#)
9312     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9313     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9315     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9316     EndEntity
9317     Require segment, "Sketch entity creation failed"
9318     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9322     doc.SketchManager.InsertSketch True
9323     Set feature = NewestFeature()
9324     Remember "axis_circle", feature
9325     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9328     doc.ClearSelection2 True
9329     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9330     Remember "curve", feature
9331     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9334     doc.ClearSelection2 True
9335     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9336     Remember "profile_plane", feature
9337     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9340     doc.ClearSelection2 True
9341     StartSketchOnFeature Ref("profile_plane")
9342     p = LocalPoint(0.01#, 0.0#, 0.0#)
9343     ProfileCentre p
9344     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9345     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9347     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9348     EndEntity
9349     Require segment, "Sketch entity creation failed"
9350     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9351     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9353     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9355     doc.SketchManager.InsertSketch True
9356     Set feature = NewestFeature()
9357     Remember "profile", feature
9358     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9361     doc.ClearSelection2 True
9362     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9364     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9365     Set feature = Ref("curve")
9366     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9368     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9369     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9376     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9379     doc.ClearSelection2 True
9380     StartSketch "XZ", Nothing, 0.0#
9381     p = LocalPoint(0.0#, 0.0#, 0.0#)
9382     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9383     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9385     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9386     EndEntity
9387     Require segment, "Sketch entity creation failed"
9388     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9390     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9392     doc.SketchManager.InsertSketch True
9393     Set feature = NewestFeature()
9394     Remember "axis_circle", feature
9395     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9398     doc.ClearSelection2 True
9399     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9400     Remember "curve", feature
9401     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9404     doc.ClearSelection2 True
9405     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9406     Remember "profile_plane", feature
9407     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9410     doc.ClearSelection2 True
9411     StartSketchOnFeature Ref("profile_plane")
9412     p = LocalPoint(0.01#, 0.0#, 0.0#)
9413     ProfileCentre p
9414     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9415     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9417     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9418     EndEntity
9419     Require segment, "Sketch entity creation failed"
9420     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9421     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9423     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9425     doc.SketchManager.InsertSketch True
9426     Set feature = NewestFeature()
9427     Remember "profile", feature
9428     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9431     doc.ClearSelection2 True
9432     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9434     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9435     Set feature = Ref("curve")
9436     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9438     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9439     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9446     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9449     doc.ClearSelection2 True
9450     StartSketch "XZ", Nothing, 0.0#
9451     p = LocalPoint(0.0#, 0.0#, 0.0#)
9452     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9453     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9455     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9456     EndEntity
9457     Require segment, "Sketch entity creation failed"
9458     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9460     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9462     doc.SketchManager.InsertSketch True
9463     Set feature = NewestFeature()
9464     Remember "axis_circle", feature
9465     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9468     doc.ClearSelection2 True
9469     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9470     Remember "curve", feature
9471     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9474     doc.ClearSelection2 True
9475     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9476     Remember "profile_plane", feature
9477     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9480     doc.ClearSelection2 True
9481     StartSketchOnFeature Ref("profile_plane")
9482     p = LocalPoint(0.01#, 0.0#, 0.0#)
9483     ProfileCentre p
9484     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9485     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9487     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9488     EndEntity
9489     Require segment, "Sketch entity creation failed"
9490     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9491     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9493     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9495     doc.SketchManager.InsertSketch True
9496     Set feature = NewestFeature()
9497     Remember "profile", feature
9498     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9501     doc.ClearSelection2 True
9502     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9504     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9505     Set feature = Ref("curve")
9506     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9508     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9509     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9516     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9519     doc.ClearSelection2 True
9520     StartSketch "XZ", Nothing, 0.0#
9521     p = LocalPoint(0.0#, 0.0#, 0.0#)
9522     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9523     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9525     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9526     EndEntity
9527     Require segment, "Sketch entity creation failed"
9528     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9530     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9532     doc.SketchManager.InsertSketch True
9533     Set feature = NewestFeature()
9534     Remember "axis_circle", feature
9535     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9538     doc.ClearSelection2 True
9539     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9540     Remember "curve", feature
9541     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9544     doc.ClearSelection2 True
9545     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9546     Remember "profile_plane", feature
9547     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9550     doc.ClearSelection2 True
9551     StartSketchOnFeature Ref("profile_plane")
9552     p = LocalPoint(0.01#, 0.0#, 0.0#)
9553     ProfileCentre p
9554     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9555     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9557     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9558     EndEntity
9559     Require segment, "Sketch entity creation failed"
9560     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9561     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9563     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9565     doc.SketchManager.InsertSketch True
9566     Set feature = NewestFeature()
9567     Remember "profile", feature
9568     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9571     doc.ClearSelection2 True
9572     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9574     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9575     Set feature = Ref("curve")
9576     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9578     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9579     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9586     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9589     doc.ClearSelection2 True
9590     StartSketch "XZ", Nothing, 0.0#
9591     p = LocalPoint(0.0#, 0.0#, 0.0#)
9592     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9593     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9595     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9596     EndEntity
9597     Require segment, "Sketch entity creation failed"
9598     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9602     doc.SketchManager.InsertSketch True
9603     Set feature = NewestFeature()
9604     Remember "axis_circle", feature
9605     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9608     doc.ClearSelection2 True
9609     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9610     Remember "curve", feature
9611     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9614     doc.ClearSelection2 True
9615     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9616     Remember "profile_plane", feature
9617     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9620     doc.ClearSelection2 True
9621     StartSketchOnFeature Ref("profile_plane")
9622     p = LocalPoint(0.01#, 0.0#, 0.0#)
9623     ProfileCentre p
9624     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9625     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9627     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9628     EndEntity
9629     Require segment, "Sketch entity creation failed"
9630     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9631     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9633     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9635     doc.SketchManager.InsertSketch True
9636     Set feature = NewestFeature()
9637     Remember "profile", feature
9638     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9641     doc.ClearSelection2 True
9642     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9644     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9645     Set feature = Ref("curve")
9646     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9648     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9649     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9656     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9659     doc.ClearSelection2 True
9660     StartSketch "XZ", Nothing, 0.0#
9661     p = LocalPoint(0.0#, 0.0#, 0.0#)
9662     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9663     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9665     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9666     EndEntity
9667     Require segment, "Sketch entity creation failed"
9668     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9670     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9672     doc.SketchManager.InsertSketch True
9673     Set feature = NewestFeature()
9674     Remember "axis_circle", feature
9675     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9678     doc.ClearSelection2 True
9679     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9680     Remember "curve", feature
9681     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9684     doc.ClearSelection2 True
9685     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9686     Remember "profile_plane", feature
9687     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9690     doc.ClearSelection2 True
9691     StartSketchOnFeature Ref("profile_plane")
9692     p = LocalPoint(0.01#, 0.0#, 0.0#)
9693     ProfileCentre p
9694     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9695     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9697     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9698     EndEntity
9699     Require segment, "Sketch entity creation failed"
9700     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9701     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9703     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9705     doc.SketchManager.InsertSketch True
9706     Set feature = NewestFeature()
9707     Remember "profile", feature
9708     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9711     doc.ClearSelection2 True
9712     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9714     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9715     Set feature = Ref("curve")
9716     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9718     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9719     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9728     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9731     doc.ClearSelection2 True
9732     StartSketch "XZ", Nothing, 0.0#
9733     p = LocalPoint(0.0#, 0.0#, 0.0#)
9734     q = LocalPoint(0.04#, 0.0#, 0.0#)
9735     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9736     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9738     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9739     EndEntity
9740     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9742     segment.ConstructionGeometry = False
9743     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9744     p = LocalPoint(0.04#, 0.0#, 0.0#)
9745     q = LocalPoint(0.04#, 0.0#, 0.005#)
9746     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9747     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9749     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9750     EndEntity
9751     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9753     segment.ConstructionGeometry = False
9754     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9755     p = LocalPoint(0.04#, 0.0#, 0.005#)
9756     q = LocalPoint(0.005#, 0.0#, 0.005#)
9757     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9758     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9760     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9761     EndEntity
9762     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9764     segment.ConstructionGeometry = False
9765     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9766     p = LocalPoint(0.005#, 0.0#, 0.005#)
9767     q = LocalPoint(0.005#, 0.0#, 0.03#)
9768     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9769     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9771     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9772     EndEntity
9773     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9775     segment.ConstructionGeometry = False
9776     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9777     p = LocalPoint(0.005#, 0.0#, 0.03#)
9778     q = LocalPoint(0.0#, 0.0#, 0.03#)
9779     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9780     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9782     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9783     EndEntity
9784     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9786     segment.ConstructionGeometry = False
9787     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9788     p = LocalPoint(0.0#, 0.0#, 0.03#)
9789     q = LocalPoint(0.0#, 0.0#, 0.0#)
9790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9791     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9793     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9794     EndEntity
9795     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9797     segment.ConstructionGeometry = False
9798     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9800     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9802     doc.SketchManager.InsertSketch True
9803     Set feature = NewestFeature()
9804     Remember "0", feature
9805     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9808     doc.ClearSelection2 True
9809     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9811     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9813     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9814     Remember "1", feature
9815     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9818     doc.ClearSelection2 True
9819     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
9820     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9822     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9823     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
9828     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
9829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9831     doc.ClearSelection2 True
9832     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
9833     Set feature = doc
9834     Remember "0", feature
End Sub
