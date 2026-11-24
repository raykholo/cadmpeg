Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.24.2 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.24.2"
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
Private Const swFmVarFillet As Long = 23
Private Const swFmSweep As Long = 17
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
Private Const swMateCOINCIDENT As Long = 0
Private Const swMateANGLE As Long = 6
Private Const swMateAlignCLOSEST As Long = 2
Private Const swSuppressFeature As Long = 0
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
Private Const swVariablePitchHelixRegionParameter_Revolution As Long = 0
Private Const swVariablePitchHelixRegionParameter_Pitch As Long = 1
Private Const swVariablePitchHelixRegionParameter_Height As Long = 2
Private Const swVariablePitchHelixRegionParameter_Diameter As Long = 3
Private Const swRefPlaneReferenceConstraint_Perpendicular As Long = 2
Private Const swRefPlaneReferenceConstraint_Coincident As Long = 4
Private Const swRefPlaneReferenceConstraint_OptionOriginOnCurve As Long = 512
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
Private poses As Object
Private fileOfLabel As Object
Private localNames As Object
Private mateFeatures As Object
Private subStack As Collection
Private currentScope As String
Private extraFiles As String
Private placementProblems As String
Private placementChecked As Long
Private placementSkipped As Long
Private placementReport As String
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
Private volumeRoute As String
Private volumeValue As Double
Private volumeBodySum As Double
Private volumeFailure As String
Private lastDimension As Object
Private widthDimension As Object
Private drivenDimensions(15) As Object
Private drivenExpected(15) As Double
Private drivenLabels(15) As String
Private drivenCount As Long
Private flangeEdges(7) As Object
Private flangeSketches(7) As Object
Private skipBuilt As Object
Private runBuild As String
' Crash guard: "recipe|candidate" -> folder name of the attempts that crashed SolidWorks in earlier runs, and this run's version.
Private crashedUnits As Object
Private runVersion As String
Private pickView As Object
Private drawingInterface As Object
Private dimensionValue As Object
' Round 9 probe mode: the candidate approach the feature functions use now ("" outside a candidate recipe, which means the first one),
' the results.json "probes" array and "probe_kept" value of the recipe in progress, the note a candidate left, the files and the
' ShowFeatureErrorDialog state of the attempt in progress.
Private probeCandidate As String
' Round 10 (W01): the start point and unit tangent (metres) of the helix SolidWorks built, read from the curve itself.
Private helixStartKnown As Boolean
Private helixStart(2) As Double
Private helixTangent(2) As Double
Private helixEndKnown As Boolean
Private helixEnd(2) As Double
Private helixEndTangent(2) As Double
' Round 13 (W01): the diagnostics of the probe note: helix length and edges, the curve start and end, the profile plane, the circle centre, the
' planar faces of the sweep, and whether the Pierce relation was added.
Private diagLengthKnown As Boolean
Private diagLength As Double
Private diagEdges As Long
Private diagStartText As String
Private diagEndText As String
Private diagPlaneText As String
Private diagCentreText As String
Private diagFacesText As String
Private diagPierceText As String
Private profileCircleRadius As Double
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
    Dim finishText As String, launched As Boolean
183     On Error GoTo Fatal
184     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
186     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
188     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
190     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
191         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
192             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
194             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
198     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
199     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
201     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
203     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
204     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
206     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
208     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
209     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
211     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
213     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
214     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
216     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
218     revision = app.RevisionNumber()
219     pieces = Split(revision, ".")
220     swMajor = CLng(pieces(0))
221     version = CStr(CLng(pieces(0)) + 1992)
222     build = "0"
223     If UBound(pieces) > 0 Then
224         build = pieces(1)
225         For i = 2 To UBound(pieces)
226             build = build & "-" & pieces(i)
        Next i
    End If
229     target = OUTPUT_FOLDER
230     Set fs = CreateObject("Scripting.FileSystemObject")
231     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
234         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
236         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
239     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
241     folder = fs.BuildPath(target, root)
242     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
244     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
245         attempt = attempt + 1
246         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
248         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
251     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
253     oldStep = app.GetUserPreferenceIntegerValue(78)
254     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
256     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
257     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
259     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
260     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
261     Set skipBuilt = CreateObject("Scripting.Dictionary")
262     runBuild = build
263     runVersion = version
264     ScanCrashes target, root, folder, version, build
265     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
266         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
268         FindBuilt target, root, version, build
269         ResolveSkips folder
    End If
271     For i = 0 To 150 - 1
    stepLabel = currentIdentity & ": Exists"
273         If skipBuilt.Exists(DesignId(i)) Then
274             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
276             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
279     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
281     Set shellApp = CreateObject("WScript.Shell")
282     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
286     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
287     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
288     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
290     AppendLog folder, "setup", "finish", 0, 0, finishText
291     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
292     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
295     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
296     On Error Resume Next
297     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
298     Resume Cleanup
Cleanup:
300     On Error Resume Next
301     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
303     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
304     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
305     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
307     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
308     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
309     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
311     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
312     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
313     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
315     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
316     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
317     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
319     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
320     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
321     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
322     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
324     If Len(finalMessage) > 0 Then
325         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
329         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
330         Err.Clear
331         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
336     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
341     noun = "recipes"
342     If total = 1 Then noun = "recipe"
343     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
344     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
354     On Error GoTo Failed
355     Set doc = Nothing
356     Set loadedDocs = Nothing
357     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
358     attemptErrorsSaved = False
359     started = Timer
360     identity = DesignId(index)
361     currentIdentity = identity
362     Set mitigations = CreateObject("Scripting.Dictionary")
363     Set primaryFailures = CreateObject("Scripting.Dictionary")
364     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
365     matrixLogged = False
366     drivenCount = 0
367     Set widthDimension = Nothing
368     apiInputs = "": callInputs = ""
369     stepLabel = identity & ": preflight"
370     status = "failed"
371     files = "[]"
372     currentFolder = folder
373     message = Unsupported(index)
374     If Len(message) = 0 Then message = MissingDependency(index, folder)
375     If Len(message) = 0 Then message = VersionGate(index, major)
376     If major < 26 Then message = "needs SolidWorks 2018+"
377     If Len(message) > 0 Then
378         status = "not_scripted"
379         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
382     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
383         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
384         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
385         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
387         AttemptDesign index, folder, True
388         ClearMarker folder
389         status = "ok"
390         files = attemptFiles
    Else
392         RunProbes index, folder, started, status, message, files
    End If
394     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
397     ClearMarker folder
398     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
399     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
400     status = "failed"
401     files = "[]"
402     Resume Finished
Finished:
404     On Error GoTo ReportFailed
405     priorRows = resultRows
406     If Len(priorRows) > 0 Then priorRows = priorRows & ","
407     GoSub PersistRow
408     On Error GoTo CleanupFailed
409     EndEntity
410     If status <> "ok" Then
411         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
413         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
415         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
417         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
419         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
421         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
423     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
425         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
427         app.CloseDoc doc.GetTitle()
    End If
429     Set doc = Nothing
430     If Not loadedDocs Is Nothing Then
431         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
433             app.CloseDoc CStr(title)
        Next title
    End If
436     Set loadedDocs = Nothing
437     On Error GoTo ReportFailed
438     GoSub PersistRow
439     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
440     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
443     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
444     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
445     status = "failed"
446     files = "[]"
447     GoSub PersistRow
448     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
451     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
453     elapsed = Timer - started
454     If elapsed < 0 Then elapsed = elapsed + 86400#
455     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
459     If status = "ok" And Len(placementReport) > 0 Then resultRow = resultRow & ",""placements"":" & Quote(placementReport)
460     If CandidateCount(index) > 0 And status <> "not_scripted" Then
461         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
463     resultRow = resultRow & "}"
464     resultRows = priorRows & resultRow
465     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
466     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
471     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
473     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
475     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
477     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
479     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
481     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
483     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
489     i = 1
490     Do While i <= Len(row)
491         c = Mid$(row, i, 1)
492         If c = "{" Then
493             depth = depth + 1
        ElseIf c = "}" Then
495             depth = depth - 1
        ElseIf c = Chr$(34) Then
497             token = ""
498             i = i + 1
499             Do While i <= Len(row)
500                 c = Mid$(row, i, 1)
501                 If c = "\" Then
502                     i = i + 1
503                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
505                     Exit Do
                Else
507                     token = token & c
                End If
509                 i = i + 1
            Loop
511             j = i + 1
512             Do While j <= Len(row) And Mid$(row, j, 1) = " "
513                 j = j + 1
            Loop
515             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
516             If isKey And token = key Then
517                 j = j + 1
518                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
519                     j = j + 1
                Loop
521                 If Mid$(row, j, 1) = Chr$(34) Then
522                     j = j + 1
523                     Do While j <= Len(row)
524                         c = Mid$(row, j, 1)
525                         If c = "\" Then
526                             j = j + 1
527                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
529                             Exit Do
                        Else
531                             JsonRowValue = JsonRowValue & c
                        End If
533                         j = j + 1
                    Loop
                End If
536                 Exit Function
            End If
        End If
539         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
547     Set fs = CreateObject("Scripting.FileSystemObject")
548     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
550     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
552         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
554             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
555                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
557                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
558                 depth = 0: inString = False
559                 For i = 1 To Len(text)
560                     c = Mid$(text, i, 1)
561                     If inString Then
562                         If c = "\" Then
563                             i = i + 1
                        ElseIf c = Chr$(34) Then
565                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
568                         inString = True
                    ElseIf c = "{" Then
570                         depth = depth + 1
571                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
573                         depth = depth - 1
574                         If depth = 0 Then
575                             row = Mid$(text, start, i - start + 1)
576                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
578                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
585     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
592     shown = IIf(Len(candidate) > 0, candidate, "-")
593     channel = FreeFile
594     Open folder & "\inprogress.txt" For Output As #channel
595     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
596     Close #channel
597     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
602     On Error Resume Next
603     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
605     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
606     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
615     Set crashedUnits = CreateObject("Scripting.Dictionary")
616     Set fs = CreateObject("Scripting.FileSystemObject")
617     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
619     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
621         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
623             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
625             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
626             found = False
    stepLabel = currentIdentity & ": FileExists"
628             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
630                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
632                 fs.MoveFile markerPath, knownPath
633                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
635                 fresh = False: found = True
            End If
637             If found Then
638                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
639                 channel = FreeFile
640                 Open knownPath For Input As #channel
641                 Do While Not EOF(channel)
642                     Line Input #channel, textLine
643                     fields = Split(textLine, vbTab)
644                     If UBound(fields) >= 1 Then
645                         sameBuild = True
646                         If UBound(fields) >= 3 Then
647                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
649                         If UBound(fields) >= 4 Then
650                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
653                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
654                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
656                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
657                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
659                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
663                 Close #channel
            End If
        End If
    Next sub1
667     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
673     For i = 0 To 150 - 1
    stepLabel = currentIdentity & ": Exists"
675         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
677     If found = 0 Then
678         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
679         Exit Sub
    End If
681     Do
682         changed = False
683         For i = 0 To 150 - 1
    stepLabel = currentIdentity & ": Exists"
685             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
686                 parts = Split(DependencyIds(i), ",")
687                 For k = 0 To UBound(parts)
688                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
690                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
692                         skipBuilt.Remove dependency
693                         rebuilt = rebuilt & " " & dependency
694                         found = found - 1
695                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
701     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
702     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
706     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
711     currentIdentity = identity
712     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
714     If Len(resultRows) > 0 Then resultRows = resultRows & ","
715     resultRows = resultRows & row
716     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
717     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
722     needle = """status"":" & Quote(status) & ",""error"""
723     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
731     identity = currentIdentity
732     BeginUnit folder, identity, probeCandidate
733     matrixLogged = False
734     drivenCount = 0
735     Set widthDimension = Nothing
736     probeNote = ""
737     Set refs = CreateObject("Scripting.Dictionary")
738     Set components = CreateObject("Scripting.Dictionary")
739     Set stateChecks = New Collection
740     Set loadedDocs = New Collection
741     ResetAssemblyState
742     Set lastFeature = Nothing
743     If IsDrawing(index) Then
744         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
746         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
748         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
749         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
750         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
752         loadedDocs.Add model.GetTitle()
    Else
754         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
757     Set doc = app.NewDocument(template, 0, 0#, 0#)
758     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
760     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
762     attemptOldErrors = doc.ShowFeatureErrorDialog
763     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
765     doc.ShowFeatureErrorDialog = False
766     BuildDesign index
767     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
769         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
771     VerifyEquations
772     If IsAssembly(index) Then PlacementChecks index
773     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
774     Set fs = CreateObject("Scripting.FileSystemObject")
775     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
776     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
777     attemptFiles = "[]"
778     If Not saveResult Then Exit Sub
779     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
781     SaveFile fs.BuildPath(folder, native)
782     If IsDrawing(index) Then
783         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
785         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
787         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
789         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
792     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
794         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
796         app.CloseDoc doc.GetTitle()
797         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
799         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
801     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & extraFiles & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
807     On Error GoTo Failed
808     helixStartKnown = False
809     helixEndKnown = False
810     AttemptDesign index, folder, saveResult
811     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
814     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
815     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
821     On Error GoTo Failed
822     If doc Is Nothing Then entityModeSaved = False
823     EndEntity
824     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
826         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
828         app.CloseDoc doc.GetTitle()
    End If
830     Set doc = Nothing
831     attemptErrorsSaved = False
832     If Not loadedDocs Is Nothing Then
833         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
835             app.CloseDoc CStr(title)
        Next title
    End If
838     Set loadedDocs = Nothing
839     Exit Sub
Failed:
841     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
842     Set doc = Nothing
843     Set loadedDocs = Nothing
844     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
849     Set fs = CreateObject("Scripting.FileSystemObject")
850     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
852         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
858     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
859     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
860     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
869     count = CandidateCount(index)
870     probesJson = ""
871     probeKept = ""
872     status = "failed"
873     For k = 1 To count
874         itemName = CandidateName(index, k)
875         elapsed = Timer - started
876         If elapsed < 0 Then elapsed = elapsed + 86400#
877         If kept And elapsed > PROBE_SECONDS Then
878             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
879             entry = ProbeEntry(itemName, False, failure, "")
880             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
882             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
883             entry = ProbeEntry(itemName, False, failure, "")
884             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
885             If Len(summary) > 0 Then summary = summary & " | "
886             summary = summary & itemName & ": " & failure
        Else
888             probeCandidate = itemName
889             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
891                 Set mitigations = CreateObject("Scripting.Dictionary")
892                 Set primaryFailures = CreateObject("Scripting.Dictionary")
893                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
895             failure = TryAttempt(index, folder, Not kept)
896             ReleaseAttempt folder
897             ClearMarker folder
898             probeCandidate = ""
899             If Len(failure) = 0 Then
900                 entry = ProbeEntry(itemName, True, "", probeNote)
901                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
902                 If Not kept Then
903                     kept = True
904                     probeKept = Left$(itemName, 60)
905                     files = attemptFiles
906                     Set keptMitigations = mitigations
907                     Set keptPrimary = primaryFailures
908                     Set keptFallback = fallbackSuccesses
                End If
            Else
911                 entry = ProbeEntry(itemName, False, failure, probeNote)
912                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
913                 If Len(summary) > 0 Then summary = summary & " | "
914                 summary = summary & itemName & ": " & failure
915                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
918         If k <= 20 Then
919             If Len(probesJson) > 0 Then probesJson = probesJson & ","
920             probesJson = probesJson & entry
        End If
    Next k
923     If kept Then
924         status = "ok"
925         Set mitigations = keptMitigations
926         Set primaryFailures = keptPrimary
927         Set fallbackSuccesses = keptFallback
    Else
929         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
936     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
937     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
942     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
944     TryTopologySelect = topology.Select4(appendSelection, data)
945     Exit Function
Failed:
947     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
952     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
953     mitigations(itemName) = mitigations(itemName) + 1
954     If primaryFailed Then
955         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
956         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
957         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
963     For Each itemName In mitigations.Keys
964         If Len(entries) > 0 Then entries = entries & " "
965         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
966         If primaryFailures.Exists(itemName) Then
967             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
970     If Len(entries) = 0 Then entries = "none"
971     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
976     For Each itemName In mitigations.Keys
977         If Len(entries) > 0 Then entries = entries & ","
978         counts = "{""count"":" & CStr(mitigations(itemName))
979         If primaryFailures.Exists(itemName) Then
980             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
982         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
984     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
989     channel = FreeFile
990     Open folder & "\FixtureBuilder.log" For Append As #channel
991     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
994     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
999     Set fs = CreateObject("Scripting.FileSystemObject")
1000     If Len(tried) > 0 Then tried = tried & "; "
1001     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
1003     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1010     Set fs = CreateObject("Scripting.FileSystemObject")
1011     Select Case kind
        Case "part"
1013             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1015             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1017             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1019     If Len(override) > 0 Then
1020         candidate = TryTemplate(override, tried)
1021         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1024     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1025     If Len(defaultTemplate) > 0 Then
1026         candidate = TryTemplate(defaultTemplate, tried)
1027         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1030     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
1032     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
1034     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1036     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1038     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1040     extension = fs.GetExtensionName(filename)
1041     For Each folder In Split(folders, ";")
1042         folder = Trim$(CStr(folder))
1043         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1045             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1046             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1048             match = fs.BuildPath(folder, "*." & extension)
1049             If Len(tried) > 0 Then tried = tried & "; "
1050             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1052             If fs.FolderExists(folder) Then
1053                 match = Dir$(match)
1054                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1056                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1057                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1058                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1063     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1067     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1073     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1074     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1080     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1082     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1084     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1086     Set manager = doc.Extension.CustomPropertyManager("")
1087     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1089         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1091         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1094     configs = doc.GetConfigurationNames()
1095     If Not IsEmpty(configs) Then
1096         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1098             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1099             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1101                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1103                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1111     text = Replace(text, "\", "\\")
1112     text = Replace(text, Chr$(34), "\" & Chr$(34))
1113     text = Replace(text, vbCr, "\r")
1114     text = Replace(text, vbLf, "\n")
1115     text = Replace(text, vbTab, "\t")
1116     For code = 0 To 31
1117         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1119     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1124     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1125     Set regex = CreateObject("VBScript.RegExp")
1126     regex.Global = True
1127     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1128     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1133     Set stream = CreateObject("ADODB.Stream")
1134     stream.Type = 2
1135     stream.Charset = "utf-8"
1136     stream.Open
1137     stream.WriteText text
1138     stream.Position = 0
1139     stream.Type = 1
1140     stream.Position = 3
1141     Set binaryStream = CreateObject("ADODB.Stream")
1142     binaryStream.Type = 1
1143     binaryStream.Open
1144     stream.CopyTo binaryStream
1145     binaryStream.SaveToFile path, 2
1146     binaryStream.Close
1147     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1151     If itemName = "last" Then
1152         Set Ref = lastFeature
    Else
1154         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1159     Require feature, "Feature API returned no feature"
1160     Set lastFeature = feature
1161     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1163     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1167     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1171     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1177     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1179     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1181     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1184     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1186     If TypeOf entity Is SldWorks.SketchSegment Then
1187         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1189         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1191         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1195         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1196         selected = TryTopologySelect(topology, appendSelection, data)
1197         afterSelect = before
1198         If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1200             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1201             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1202             If Select4Grew(appendSelection, before, afterSelect) Then
1203                 RecordMitigation "select4-false-but-selected", True
1204                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1205                 selected = True
            End If
        End If
1208         If Not selected Then
1209             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1211             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1212                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1214             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1222     If appendSelection Then
1223         Select4Grew = (after = before + 1)
    Else
1225         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1234     If Not appendSelection Then Exit Function
1235     RecordMitigation "multiselect2-append-count", True
1236     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1237     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1238     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1239     If after <> before + 1 Then Exit Function
1240     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1241     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1247     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1248     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1249     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1250     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1257     callInputs = kind & " point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    stepLabel = currentIdentity & ": GetBodies2"
1259     bodies = PartDocument(doc).GetBodies2(0, False)
1260     If Not IsEmpty(bodies) Then
1261         For Each body In bodies
1262             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1264                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1267                 entities = body.GetEdges()
            End If
1269             If Not IsEmpty(entities) Then
1270                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1272                     closeFlag = entity.GetClosestPointOn(x, y, z)
1273                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1274                     matches = False
1275                     If distance <= 0.0000001 ^ 2 Then
1276                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1278                             normal = entity.Normal
1279                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1282                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1284                             tangent = curve.Evaluate2(closeFlag(3), 1)
1285                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1286                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1289                     If matches Then
1290                         count = count + 1
1291                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1297     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1303     doc.ClearSelection2 True
1304     If Not face Is Nothing Then
1305         sketchPlane = "face"
1306         Pick face, False, 0
    Else
1308         sketchPlane = plane
1309         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1311         Set feature = doc.FirstFeature()
1312         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1314             If feature.GetTypeName2() = "RefPlane" Then
1315                 If count = wanted Then Exit Do
1316                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1319             Set feature = feature.GetNextFeature()
        Loop
1321         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1323         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1324         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1326             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1327             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1329             doc.ClearSelection2 True
1330             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1332             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1336     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1338     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
1342     Set InsertComponent = InsertFile(recipe, ".sldprt", itemName, transform, grounded)
End Function

Private Function InsertSubassembly(ByVal file As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    ' A subassembly saved earlier in this run (BeginSubassembly .. EndSubassembly) goes in like a part, from its own .sldasm file.
1347     Set InsertSubassembly = InsertFile(file, ".sldasm", itemName, transform, grounded)
1348     fileOfLabel(currentScope & "|" & itemName) = file
End Function

Private Function InsertFile(ByVal recipe As String, ByVal extension As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long, documentType As Long
1353     path = currentFolder & "\" & recipe & extension
1354     documentType = swDocPART
1355     If extension = ".sldasm" Then documentType = swDocASSEMBLY
    stepLabel = currentIdentity & ": OpenDoc6"
1357     Set model = app.OpenDoc6(path, documentType, 1, "", errors, warnings)
1358     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1359     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1361     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1363     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1364     Require active, "Assembly activation failed"
1365     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1367     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1368     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1370     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1371     Set components(itemName) = component
1372     poses(currentScope & "|" & itemName) = transform
1373     Ground component, grounded
1374     Set InsertFile = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1379     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1381     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1382     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1384         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1387         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Sub ResetAssemblyState()
    ' Round 19 (A11 and up): what one assembly recipe remembers about its components, subassembly files, mates and read-back.
1393     Set poses = CreateObject("Scripting.Dictionary")
1394     Set fileOfLabel = CreateObject("Scripting.Dictionary")
1395     Set localNames = CreateObject("Scripting.Dictionary")
1396     Set mateFeatures = CreateObject("Scripting.Dictionary")
1397     Set subStack = New Collection
1398     currentScope = ""
1399     extraFiles = ""
1400     placementProblems = ""
1401     placementChecked = 0
1402     placementSkipped = 0
1403     placementReport = ""
End Sub

Private Sub BeginSubassembly(ByVal file As String)
    ' The subassembly is built first, in a document of its own; the top assembly's state is put aside until EndSubassembly.
    stepLabel = currentIdentity & ": Add"
1409     subStack.Add Array(doc, components, loadedDocs, currentScope)
1410     Set components = CreateObject("Scripting.Dictionary")
1411     Set loadedDocs = New Collection
1412     currentScope = file
    stepLabel = currentIdentity & ": NewDocument"
1414     Set doc = app.NewDocument(ResolveTemplate("assembly"), 0, 0#, 0#)
1415     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened for the subassembly " & file
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
1417     doc.ShowFeatureErrorDialog = False
End Sub

Private Sub EndSubassembly(ByVal file As String)
    ' Save the subassembly under its recipe name beside the top file, close it, and activate the top assembly again.
    Dim saved As Variant, itemName As Variant, title As Variant, errors As Long, active As Object
    stepLabel = currentIdentity & ": EditRebuild3"
1424     If Not doc.EditRebuild3() Then Err.Raise 5, , "Subassembly rebuild failed"
    stepLabel = currentIdentity & ": Keys"
1426     For Each itemName In components.Keys
    stepLabel = currentIdentity & ": Name2"
1428         localNames(file & "|" & CStr(itemName)) = CStr(components(itemName).Name2)
    Next itemName
1430     BlankProperties
1431     SaveFile currentFolder & "\" & file & ".sldasm"
    stepLabel = currentIdentity & ": CloseDoc"
1433     app.CloseDoc doc.GetTitle()
1434     For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
1436         app.CloseDoc CStr(title)
    Next title
    stepLabel = currentIdentity & ": Count"
1439     saved = subStack(subStack.Count)
    stepLabel = currentIdentity & ": Remove"
1441     subStack.Remove subStack.Count
1442     Set doc = saved(0)
1443     Set components = saved(1)
1444     Set loadedDocs = saved(2)
1445     currentScope = CStr(saved(3))
1446     If InStr(extraFiles, Quote(file & ".sldasm")) = 0 Then extraFiles = extraFiles & "," & Quote(file & ".sldasm")
    stepLabel = currentIdentity & ": ActivateDoc3"
1448     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1449     Require active, "Assembly activation failed"
1450     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
End Sub

Private Sub PickReference(ByVal componentName As String, ByVal which As String, ByVal appendSelection As Boolean)
    ' A component's origin point or default plane (Front, Top, Right), or the assembly's own when componentName is empty: SelectByID2 of
    ' Name@Instance@Assembly. The names are localised, so the planes and the origin are found by position and type. The selection count
    ' must grow by one; the return value alone is not trusted.
    Dim model As Object, component As Object, feature As Object, planes(2) As String, origin As String, count As Long
    Dim baseName As String, kind As String, title As String, fullName As String, returned As Boolean
    Dim before As Long, after As Long, attempts As Long, i As Long
1460     If Len(componentName) > 0 Then
1461         Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1463         Set model = component.GetModelDoc2()
1464         Require model, "Component model is not loaded"
    Else
1466         Set model = doc
    End If
1468     origin = "Origin"
    stepLabel = currentIdentity & ": FirstFeature"
1470     Set feature = model.FirstFeature()
1471     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1473         If feature.GetTypeName2() = "RefPlane" And count < 3 Then
    stepLabel = currentIdentity & ": Name"
1475             planes(count) = CStr(feature.Name)
1476             count = count + 1
        ElseIf feature.GetTypeName2() = "OriginProfileFeature" Then
    stepLabel = currentIdentity & ": Name"
1479             origin = CStr(feature.Name)
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1482         Set feature = feature.GetNextFeature()
    Loop
1484     If count <> 3 Then Err.Raise 5, , "The document has " & CStr(count) & " default reference planes, not 3"
1485     If which = "Origin" Then
1486         baseName = "Point1@" & origin
1487         kind = "EXTSKETCHPOINT"
    Else
1489         baseName = planes(IIf(which = "Front", 0, IIf(which = "Top", 1, 2)))
1490         kind = "PLANE"
    End If
    stepLabel = currentIdentity & ": GetTitle"
1493     title = doc.GetTitle()
1494     If LCase$(Right$(title, 7)) = ".sldasm" Then title = Left$(title, Len(title) - 7)
1495     attempts = 1
1496     If Len(componentName) > 0 Then attempts = 2
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1498     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1499     For i = 0 To attempts - 1
1500         If Len(componentName) = 0 Then
1501             fullName = baseName
        ElseIf i = 0 Then
    stepLabel = currentIdentity & ": Name2"
1504             fullName = baseName & "@" & component.Name2 & "@" & title
        Else
    stepLabel = currentIdentity & ": Name2"
1507             fullName = baseName & "@" & component.Name2
        End If
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
1510         returned = doc.Extension.SelectByID2(fullName, kind, 0#, 0#, 0#, appendSelection, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1512         after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1513         If after = before + 1 Then
1514             If i > 0 Then
1515                 RecordMitigation "reference-select-without-assembly-name", True, True
1516                 fallbackSuccesses("reference-select-without-assembly-name") = fallbackSuccesses("reference-select-without-assembly-name") + 1
            End If
1518             Exit Sub
        End If
    Next i
1521     Err.Raise 5, , "Selecting " & kind & " " & which & " of " & componentName & " in the assembly did not select it: SelectByID2 returned " & CStr(returned) & ", " & CStr(before) & " selected before and " & CStr(after) & " after (last name tried: " & fullName & ")"
End Sub

Private Function TryMate(ByVal mateName As String, ByVal number As Long, ByVal planLabel As String, ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    ' One AddMate5 attempt of a coincident, distance or angle limit mate: its inputs and its error code go to the log. Nothing when refused.
    Dim errors As Long, made As Object, selected As Long
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1528     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
1529     If selected <> 2 Then Err.Raise 5, , "Mate " & mateName & ": " & CStr(selected) & " objects selected, not 2" & SelectionSummary()
    stepLabel = currentIdentity & ": AddMate5"
1531     Set made = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1532     AppendLog currentFolder, currentIdentity, "option", 0, 0, "mate " & mateName & " plan " & CStr(number) & " (" & planLabel & "): AddMate5" & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, angle, angleUpper, angleLower)) & " -> error " & CStr(errors) & ", " & IIf(made Is Nothing, "no mate", "a mate")
1533     If errors = swAddMateError_NoError Then Set TryMate = made
End Function

Private Function PoseError(ByVal label As String) As Double
    ' How far (metres) a placed component is from the pose it was inserted at.
    Dim wanted As Variant, values As Variant, i As Long, worst As Double
1539     wanted = poses(currentScope & "|" & label)
    stepLabel = currentIdentity & ": GetTotalTransform"
1541     values = components(label).GetTotalTransform(True).ArrayData
1542     For i = 9 To 11
1543         If Abs(CDbl(values(i)) - CDbl(wanted(i))) > worst Then worst = Abs(CDbl(values(i)) - CDbl(wanted(i)))
    Next i
1545     PoseError = worst
End Function

Private Sub RememberMate(ByVal mateName As String)
    ' The newest mate feature is the last sub-feature of the assembly's MateGroup.
    Dim group As Object, feature As Object, newest As Object
    stepLabel = currentIdentity & ": FirstFeature"
1552     Set feature = doc.FirstFeature()
1553     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1555         If feature.GetTypeName2() = "MateGroup" Then Set group = feature
    stepLabel = currentIdentity & ": GetNextFeature"
1557         Set feature = feature.GetNextFeature()
    Loop
1559     Require group, "The assembly has no MateGroup feature"
    stepLabel = currentIdentity & ": GetFirstSubFeature"
1561     Set feature = group.GetFirstSubFeature()
1562     Do While Not feature Is Nothing
1563         Set newest = feature
    stepLabel = currentIdentity & ": GetNextSubFeature"
1565         Set feature = feature.GetNextSubFeature()
    Loop
1567     Require newest, "The MateGroup has no mate"
1568     Set mateFeatures(mateName) = newest
End Sub

Private Sub SuppressMate(ByVal mateName As String)
    Dim feature As Object, states As Variant
    stepLabel = currentIdentity & ": Exists"
1574     If Not mateFeatures.Exists(mateName) Then Err.Raise 5, , "No mate named " & mateName & " was made before this step"
1575     Set feature = mateFeatures(mateName)
    stepLabel = currentIdentity & ": SetSuppression2"
1577     If Not feature.SetSuppression2(swSuppressFeature, swThisConfiguration, Empty) Then Err.Raise 5, , "Suppressing mate " & mateName & " failed"
    stepLabel = currentIdentity & ": IsSuppressed2"
1579     states = feature.IsSuppressed2(swThisConfiguration, Empty)
1580     If Not IsArray(states) Then Err.Raise 5, , "Mate " & mateName & ": IsSuppressed2 returned no array after SetSuppression2"
1581     If Not states(LBound(states)) Then Err.Raise 5, , "Mate " & mateName & " is not suppressed after SetSuppression2"
End Sub

Private Function LocateComponent(ByVal path As String) As Object
    ' The component an answer-key path ("mid/pair/block") names: the top-level label, then each subassembly's local instance name
    ' found among IComponent2.GetChildren.
    Dim labels As Variant, i As Long, component As Object, file As String, local As String, children As Variant, child As Variant
    Dim matches As Long, found As Object, suffix As String, topLabel As String
1589     labels = Split(path, "/")
1590     topLabel = CStr(labels(0))
    stepLabel = currentIdentity & ": Exists"
1592     If Not components.Exists(topLabel) Then Err.Raise 5, , "No component " & topLabel & " in the assembly"
1593     Set component = components(topLabel)
    stepLabel = currentIdentity & ": Exists"
1595     If fileOfLabel.Exists("|" & topLabel) Then file = fileOfLabel("|" & topLabel)
1596     For i = 1 To UBound(labels)
    stepLabel = currentIdentity & ": Exists"
1598         If Not localNames.Exists(file & "|" & CStr(labels(i))) Then Err.Raise 5, , "Subassembly " & file & " has no component " & CStr(labels(i))
1599         local = localNames(file & "|" & CStr(labels(i)))
1600         matches = 0
    stepLabel = currentIdentity & ": GetChildren"
1602         children = component.GetChildren()
1603         If IsArray(children) Then
1604             For Each child In children
    stepLabel = currentIdentity & ": Name2"
1606                 suffix = CStr(child.Name2)
1607                 If InStrRev(suffix, "/") > 0 Then suffix = Mid$(suffix, InStrRev(suffix, "/") + 1)
1608                 If suffix = local Then
1609                     matches = matches + 1
1610                     Set found = child
                End If
            Next child
        End If
    stepLabel = currentIdentity & ": Name2"
1615         If matches <> 1 Then Err.Raise 5, , CStr(matches) & " children of " & CStr(component.Name2) & " are named " & local
1616         Set component = found
    stepLabel = currentIdentity & ": Exists"
1618         If fileOfLabel.Exists(file & "|" & CStr(labels(i))) Then file = fileOfLabel(file & "|" & CStr(labels(i))) Else file = ""
    Next i
1620     Set LocateComponent = component
End Function

Private Sub CheckPlacement(ByVal path As String, ByVal t As Variant, ByVal rotation As Variant, ByVal scoreT As Boolean, ByVal scoreR As Boolean)
    ' Round 19: the world transform of one leaf instance against expect.json (t 0.01 mm, R 1e-4). ArrayData is row-vector: array row i is
    ' the world image of local axis i, so R(i, j) = values(3 * j + i). A mismatch is a problem for the report, never an error.
    Dim component As Object, values As Variant, i As Long, j As Long, worst As Double, worstSame As Double, worstFlipped As Double, reason As String
1627     On Error Resume Next
1628     Set component = LocateComponent(path)
    stepLabel = currentIdentity & ": GetTotalTransform"
1630     If Err.Number = 0 Then values = component.GetTotalTransform(True).ArrayData
1631     If Err.Number <> 0 Then reason = Err.Description
1632     On Error GoTo 0
1633     If Len(reason) > 0 Or component Is Nothing Then
1634         placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & path & ": cannot read it (" & reason & ")"
1635         Exit Sub
    End If
1637     placementChecked = placementChecked + 1
1638     If scoreT Then
1639         For i = 0 To 2
1640             If Abs(CDbl(values(9 + i)) * 1000# - CDbl(t(i))) > worst Then worst = Abs(CDbl(values(9 + i)) * 1000# - CDbl(t(i)))
        Next i
1642         If worst > 0.01 Then placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & path & ": t = (" & NoteList(Array(CDbl(values(9)) * 1000#, CDbl(values(10)) * 1000#, CDbl(values(11)) * 1000#)) & ") mm, expected (" & NoteList(t) & ")"
    End If
1644     If scoreR Then
1645         For i = 0 To 2
1646             For j = 0 To 2
1647                 If Abs(CDbl(values(3 * j + i)) - CDbl(rotation(3 * i + j))) > worstSame Then worstSame = Abs(CDbl(values(3 * j + i)) - CDbl(rotation(3 * i + j)))
1648                 If Abs(CDbl(values(3 * i + j)) - CDbl(rotation(3 * i + j))) > worstFlipped Then worstFlipped = Abs(CDbl(values(3 * i + j)) - CDbl(rotation(3 * i + j)))
            Next j
        Next i
1651         If worstSame > 0.0001 Then placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & path & ": R differs from expect.json by " & NoteNumber(worstSame) & IIf(worstFlipped <= 0.0001, " (it matches when read the other way round)", "")
    End If
End Sub

Private Sub FinishPlacements()
1656     If placementChecked + placementSkipped = 0 And Len(placementProblems) = 0 Then Exit Sub
1657     If Len(placementProblems) = 0 Then
1658         placementReport = "pass (" & CStr(placementChecked) & " instances read back, " & CStr(placementSkipped) & " suppressed not read)"
    Else
1660         placementReport = "fail (" & CStr(UBound(Split(placementProblems, "; ")) + 1) & " of " & CStr(placementChecked) & "): " & placementProblems
    End If
1662     AppendLog currentFolder, currentIdentity, "placement check", 0, 0, placementReport
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1667     Set assemblyDoc = doc
1668     On Error GoTo Failed
1669     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1671     Set doc = component.GetModelDoc2()
1672     Require doc, "Component model is not loaded"
1673     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1674     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1676     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1677     Require ComponentGeom, "Component entity mapping failed"
1678     Exit Function
Failed:
1680     message = "(line " & CStr(Erl) & "): " & Err.Description
1681     Set doc = assemblyDoc
1682     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1690     If Left$(probeCandidate, 4) <> "face" Then
1691         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1692         Exit Function
    End If
1694     Set assemblyDoc = doc
1695     On Error GoTo Failed
1696     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1698     Set doc = component.GetModelDoc2()
1699     Require doc, "Component model is not loaded"
1700     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1701     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1703     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1705     faces = edge.GetTwoAdjacentFaces2()
1706     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1707     For i = LBound(faces) To UBound(faces)
1708         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1710         normal = face.Normal
1711         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1713         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1714             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1715             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1717                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1718                 Exit For
            End If
        End If
    Next i
1722     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1723     Exit Function
Failed:
1725     message = "(line " & CStr(Erl) & "): " & Err.Description
1726     Set doc = assemblyDoc
1727     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1732     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1736     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1742     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1743     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1747         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1749         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1750         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1751         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1752         upper = 0#
1753         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1755         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1756         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1759     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1760     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1770     callInputs = "cylindrical face point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    stepLabel = currentIdentity & ": GetBodies2"
1772     bodies = PartDocument(doc).GetBodies2(0, False)
1773     If Not IsEmpty(bodies) Then
1774         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1776             entities = body.GetFaces()
1777             If Not IsEmpty(entities) Then
1778                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1780                     closeFlag = entity.GetClosestPointOn(x, y, z)
1781                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1783                         Set surface = entity.GetSurface()
1784                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1786                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1788                                 params = surface.CylinderParams
1789                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1790                                 If length > 0 Then
1791                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1792                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1793                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1794                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1795                                     If size > 0.000000001 Then
1796                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1797                                             count = count + 1
1798                                             Set CylinderFace = entity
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
1809     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1814     Set assemblyDoc = doc
1815     On Error GoTo Failed
1816     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1818     Set doc = component.GetModelDoc2()
1819     Require doc, "Component model is not loaded"
1820     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1821     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1823     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1824     Require ComponentCylinderGeom, "Component entity mapping failed"
1825     Exit Function
Failed:
1827     message = "(line " & CStr(Erl) & "): " & Err.Description
1828     Set doc = assemblyDoc
1829     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1838     box = component.GetBox(False, False)
1839     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1840     If nx <> 0 Then
1841         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1843         index = 1: sign = ny: plane = py
    Else
1845         index = 2: sign = nz: plane = pz
    End If
1847     a = sign * (box(index) - plane)
1848     b = sign * (box(index + 3) - plane)
1849     low = a: high = b
1850     If b < a Then
1851         low = b: high = a
    End If
1853     centre = (low + high) / 2
1854     If wantOutside Then
1855         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1857         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1859     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1866     Set surface = entity.GetSurface()
1867     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1869     params = surface.CylinderParams
1870     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1871     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1876     For Each item In values
1877         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1883     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1885     For Each key In components.Keys
1886         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1888         map(CStr(key)) = CStr(component.Name2)
    Next key
1890     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1901     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1902         RecordMitigation "showconfiguration-already-active", False, True
1903         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1906     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1908     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1909     If nowActive = configName Then
1910         If Not shown Then
1911             RecordMitigation "showconfiguration-false-but-active", True, True
1912             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1914         Exit Sub
    End If
1916     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1925     Set configManager = doc.ConfigurationManager
1926     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1928     existing = doc.GetConfigurationNames()
1929     If Not IsEmpty(existing) Then
1930         For Each item In existing
1931             If Len(names) > 0 Then names = names & ", "
1932             names = names & CStr(item)
1933             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1937     Set config = configManager.ActiveConfiguration
1938     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1940     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1943     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1944     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1946     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1948     If config.Name <> configName Then
1949         RecordMitigation "configuration-activate-after-add", True, True
1950         ActivateConfiguration doc, configName, "the new configuration"
1951         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1953     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1956         instance = CStr(components(CStr(item)).Name2)
1957         statuses = ""
1958         For attempt = 0 To 1
1959             If attempt = 1 Then
1960                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1962                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1965             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1967             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1968             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1969             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1971             status = component.SetSuppression2(0)
1972             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1973             If status = swSuppressionChangeOk Then
1974                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1975                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1976                 Exit For
            End If
        Next attempt
1979         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1981     wanted = master
1982     If requestedActive <> "master" Then wanted = configName
1983     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1985     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1987     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1988     Set entry = CreateObject("Scripting.Dictionary")
1989     entry("kind") = "configuration"
1990     entry("master") = master
1991     entry("name") = configName
1992     entry("active") = wanted
1993     entry("targets") = targets
1994     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1996     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2004     Set configManager = doc.ConfigurationManager
2005     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
2007     Set config = configManager.ActiveConfiguration
2008     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
2010     states = config.GetDisplayStates()
2011     If Not IsEmpty(states) Then
2012         For Each item In states
2013             If Len(names) > 0 Then names = names & ", "
2014             names = names & CStr(item)
2015             defaultState = CStr(item)
2016             count = count + 1
        Next item
    End If
2019     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
2020     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
2022     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
2024     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
2025     For Each item In targets
2026         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
2028         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
2030         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
2032             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
2034             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
2036             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
2037             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
2040     wanted = defaultState
2041     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
2043     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
2044     Set entry = CreateObject("Scripting.Dictionary")
2045     entry("kind") = "display_state"
2046     entry("default") = defaultState
2047     entry("name") = stateName
2048     entry("active") = wanted
2049     entry("targets") = targets
2050     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
2052     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
2057     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
2059     everyComponent = AssemblyDocument(model).GetComponents(True)
2060     If Not IsEmpty(everyComponent) Then
2061         For Each item In everyComponent
2062             Set component = item
    stepLabel = currentIdentity & ": Name2"
2064             Set parts(CStr(component.Name2)) = component
        Next item
    End If
2067     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
2075     existing = model.GetConfigurationNames()
2076     For Each item In existing
2077         If Len(names) > 0 Then names = names & ", "
2078         names = names & CStr(item)
2079         count = count + 1
2080         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
2082     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
2084     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
2086     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
2088     active = config.Name
2089     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
2090     Set instanceMap = entry("components")
2091     For Each item In existing
2092         ActivateConfiguration model, CStr(item), "saved configuration"
2093         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
2095         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
2097             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
2098             Set component = parts(CStr(instanceMap(label)))
2099             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
2101             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
2104     ActivateConfiguration model, active, "saved configuration (reactivating)"
2105     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
2110     Set parts = SavedComponents(model)
2111     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
2113     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
2115         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
2116         Set component = parts(CStr(instanceMap(label)))
2117         expected = swComponentVisible
2118         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
2120         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2128     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
2130     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
2132     states = config.GetDisplayStates()
2133     For Each item In states
2134         If Len(names) > 0 Then names = names & ", "
2135         names = names & CStr(item)
2136         count = count + 1
2137         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
2139     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
2141     CheckVisibility model, entry, CStr(entry("active"))
2142     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
2144         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
2145         CheckVisibility model, entry, CStr(item)
    Next item
2147     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
2154     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
2155     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
2156     Require model, "The saved assembly could not be reopened to read its states back"
2157     On Error GoTo Failed
2158     For Each entry In stateChecks
2159         If Len(report) > 0 Then report = report & "; "
2160         If CStr(entry("kind")) = "configuration" Then
2161             report = report & ReadBackConfiguration(model, entry)
        Else
2163             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
2167     app.CloseDoc model.GetTitle()
2168     CheckSavedStates = "saved file read back: " & report
2169     Exit Function
Failed:
2171     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
2173     app.CloseDoc model.GetTitle()
2174     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
2179     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
2181     Set feature = doc.FirstFeature()
2182     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2184         If feature.GetTypeName2() = "RefPlane" Then
2185             If count = wanted Then Exit Do
2186             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2189         Set feature = feature.GetNextFeature()
    Loop
2191     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
2193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2195     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
2196     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
2198         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
2199         Require feature, "Reference plane failed"
2200         Set feature = NewestFeature()
    End If
2202     Require feature, "Reference plane failed"
2203     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2209     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
2211     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2213     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
2214     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2216     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
2218     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
2220     doc.ClearSelection2 True
2221     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
2223     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
2224     Set WorldAxis = NewestFeature()
2225     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
2231     Set vertex = edge.GetStartVertex()
2232     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
2234     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
2236     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
2237     For i = 0 To 1
2238         Set vertex = vertices(i)
2239         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
2241         point = vertex.GetPoint()
2242         If PointDistance(point, startPoint) <= 0.0000001 Then
2243             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
2245             radii(i) = endRadius
        Else
2247             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
2250     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
2251     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
2255     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
2261     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
2262     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
2264     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
2269     ReDim result(LBound(values) To UBound(values))
2270     For i = LBound(values) To UBound(values)
2271         result(i) = CDbl(values(i))
    Next i
2273     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
2278     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
2280     Set point = app.GetMathUtility().CreatePoint(coordinates)
2281     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2283     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
2285     Set point = point.MultiplyTransform(sketchTransform)
2286     Require point, "Math point transform failed"
    ' Revisions 34.4.0 and 31.5.0 (SolidWorks 2023) both returned (0,0,0) off the XY plane.
    ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
2290     values = point.ArrayData
2291     RecordMitigation "arraydata-copy-always"
2292     If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
2293         LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
    Else
2295         LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2306     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2307     matrix = TransformValues(sketchTransform)
2308     If Not MatrixUsable(matrix) Then Exit Function
2309     localValues = MatrixPoint(matrix, x, y, z)
    ' All three coordinates: cvl's revision 31.5.0 W01f centre was off the profile plane (sketch z -7.9e-4 m).
2311     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2 + (localValues(2) - CDbl(values(2))) ^ 2) <= 0.000000001 Then Exit Function
2312     RecordMitigation "localpoint-arraydata-mismatch"
2313     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2316     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2325     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2326     If planar Then
2327         mapped = PlaneMap(x, y, z)
2328         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2329             RecoverLocalPoint = mapped
2330             Exit Function
        End If
    End If
2333     RecordMitigation "localpoint-zero-detected"
2334     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2335     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2336     If Not matrixLogged Then
2337         If IsArray(matrix) Then
2338             note = note & " matrix=" & NumberList(matrix)
        Else
2340             note = note & " matrix=unavailable"
        End If
2342         matrixLogged = True
    End If
2344     If MatrixUsable(matrix) Then
2345         localValues = MatrixPoint(matrix, x, y, z)
2346         If planar Then
2347             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2348                 RecordMitigation "localpoint-matrix-mismatch"
2349                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2350                 localValues = Empty
            End If
        End If
2353         If IsArray(localValues) Then
2354             RecordMitigation "localpoint-matrix"
2355             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2356             RecoverLocalPoint = localValues
2357             Exit Function
        End If
    End If
2360     If planar Then
2361         RecordMitigation "localpoint-planemap"
2362         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2363         RecoverLocalPoint = mapped
2364         Exit Function
    End If
2366     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2367     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2373     On Error GoTo Failed
2374     TransformValues = sketchTransform.ArrayData
2375     Exit Function
Failed:
2377     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2383     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2393     If Not IsArray(matrix) Then Exit Function
2394     first = LBound(matrix)
2395     If UBound(matrix) - first < 12 Then Exit Function
2396     For i = 0 To 12
2397         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2399     For i = 0 To 2
2400         For j = 0 To 2
2401             dot = 0#
2402             For k = 0 To 2
2403                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2405             expected = 0#
2406             If i = j Then expected = 1#
2407             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2410     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2416     first = LBound(matrix)
2417     scaleFactor = CDbl(matrix(first + 12))
2418     For j = 0 To 2
2419         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2421     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2426     For i = LBound(values) To UBound(values)
2427         If i > LBound(values) Then text = text & ","
2428         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2430     NumberList = text
End Function

Private Sub BeginEntity()
2434     oldAddToDB = doc.SketchManager.AddToDB
2435     entityModeSaved = True
2436     doc.SketchManager.AddToDB = True
2437     RecordMitigation "addtodb-always"
2438     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2442     If Not entityModeSaved Then Exit Sub
2443     doc.SketchManager.AddToDB = oldAddToDB
2444     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2450     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2452     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2454     Set display = doc.AddDimension2(x, y, z)
2455     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2457     Set value = display.GetDimension2(0)
2458     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2460     value.SystemValue = size
2461     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2468     Set equations = doc.GetEquationMgr()
2469     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2471     index = equations.Add2(equations.GetCount(), text, True)
2472     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2478     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2480     text = """" & target.FullName & """ = " & rightSide
2481     AddEquation text
2482     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2483     Set drivenDimensions(drivenCount) = target
2484     drivenExpected(drivenCount) = expected
2485     drivenLabels(drivenCount) = label & ": " & text
2486     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2491     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2493         measured = drivenDimensions(i).SystemValue
2494         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2502     Set feature = doc.FeatureByPositionReverse(0)
2503     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2505         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2507     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2513     Set feature = doc.FirstFeature()
2514     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2516         If feature.GetTypeName2() = wanted Then
2517             Set FindFeature = feature
2518             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2521         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2527     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2528     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
2535     On Error Resume Next
    stepLabel = currentIdentity & ": CreateMassProperty2" & " " & apiInputs & " " & callInputs
2537     Set massProperty = doc.Extension.CreateMassProperty2()
2538     If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": UseSystemUnits"
2540     massProperty.UseSystemUnits = True
2541     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": AccuracyLevel"
2543     massProperty.AccuracyLevel = 2
2544     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": IncludeHiddenBodiesOrComponents"
2546     massProperty.IncludeHiddenBodiesOrComponents = True
2547     Err.Clear
    stepLabel = currentIdentity & ": Recalculate"
2549     massProperty.Recalculate
2550     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": Volume"
2552     value = CDbl(massProperty.Volume) * 1000000000#
2553     If Err.Number <> 0 Then GoTo Finish
2554     If value > 0 Then AccurateVolume = value
Finish:
2556     If Err.Number <> 0 Then failure = CleanError(Err.Description)
2557     Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
2563     bodies = SolidBodies()
2564     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2566         properties = body.GetMassProperties(1#)
2567         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2569     volumeBodySum = total * 1000000000#
2570     accurate = AccurateVolume(failure)
2571     volumeFailure = failure
2572     If accurate > 0 Then
2573         volumeRoute = "IMassProperty2.AccuracyLevel=2"
2574         MeasuredVolume = accurate
    Else
2576         volumeRoute = "body-sum"
2577         MeasuredVolume = volumeBodySum
    End If
2579     volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2585     bodies = SolidBodies()
2586     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2588         properties = body.GetMassProperties(1#)
2589         total = total + CDbl(properties(LBound(properties) + 3))
2590         For i = 0 To 2
2591             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2594     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2595     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2602     direction(axisIndex) = side
2603     bodies = SolidBodies()
2604     first = True
2605     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2607         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2608         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2613         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2614         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2620     measured = MeasuredVolume()
2621     tolerance = 0.0001 * Abs(expected)
2622     If tolerance < 0.05 Then tolerance = 0.05
2623     AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
2624     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2625     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2630     measured = MeasuredExtreme(axisIndex, side)
2631     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2632     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2633     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2638     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2639     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2640     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
    Dim flangeFeature As Object, flangeData As Object
2646     Set feature = FindFeature("SheetMetal")
2647     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2649     Set sheetData = feature.GetDefinition()
2650     Require sheetData, "Sheet-Metal feature data unavailable"
    ' S02j: an Edge-Flange with its own bend radius / bend allowance is what the portal reads, so it is what is checked.
2652     Set flangeFeature = FindFeature("EdgeFlange")
    stepLabel = currentIdentity & ": GetDefinition"
2654     If Not flangeFeature Is Nothing Then Set flangeData = flangeFeature.GetDefinition()
2655     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius"
    stepLabel = currentIdentity & ": BendRadius"
2659             measured = sheetData.BendRadius * 1000#
2660             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2662                 If Not flangeData.UseDefaultBendRadius Then measured = flangeData.BendRadius * 1000#
            End If
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2666             Set allowance = sheetData.GetCustomBendAllowance()
2667             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2669                 If Not flangeData.UseDefaultBendAllowance Then Set allowance = flangeData.GetCustomBendAllowance()
            End If
2671             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2673             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2675             measured = allowance.KFactor
    End Select
2677     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2678     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2682     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2683     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2689     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2691         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2692         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2694         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2696         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2701     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2702     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2712     baseRoute = ""
2713     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2714     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2715     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2717     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2718     If Not feature Is Nothing Then
2719         baseRoute = "insert"
2720         Set BaseFlangeFeature = feature
2721         Exit Function
    End If
2723     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2727     RecordMitigation "baseflange-doc-example", True, True
2728     PrepareBaseFlange profileFeature, kFactor, False
2729     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2731     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2732     If Not feature Is Nothing Then
2733         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2735         Set sheet = FindFeature("SheetMetal")
2736         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2738         Set sheetData = sheet.GetDefinition()
2739         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2741         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2743         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2745         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2747         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2749         sheetData.ReleaseSelectionAccess
2750         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2751         baseRoute = "insert"
2752         Set BaseFlangeFeature = feature
2753         Exit Function
    End If
2755     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2757     RecordMitigation "baseflange-featuredata", True, True
2758     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2759     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2761     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2762     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2764     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2766     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2769     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2771         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2773         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2776         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2779     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2781     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2783     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2785     Set feature = doc.FeatureManager.CreateFeature(baseData)
2786     If Not feature Is Nothing Then
2787         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2788         baseRoute = "featuredata"
2789         Set BaseFlangeFeature = feature
2790         Exit Function
    End If
2792     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2793     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2799     Set flange = FindFeature("SMBaseFlange")
2800     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2802     Set baseFlangeData = flange.GetDefinition()
2803     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2805     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2806     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2808         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2810         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2813         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2815         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2818     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2820     baseFlangeData.ReleaseSelectionAccess
2821     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2822     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2827     near = MeasuredExtreme(axisIndex, -side)
2828     far = MeasuredExtreme(axisIndex, side)
2829     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2830         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2832         BaseFlangeSide = "wrong"
    Else
2834         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2839     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2844     doc.EditUndo2 1
2845     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2854     Set profileFeature = lastFeature
2855     Require profileFeature, "Base flange profileFeature sketch missing"
2856     origin = planeOffset * 1000#
2857     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2859     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2860     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2861     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2862     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2864         RecordMitigation "baseflange-thicken-reverse", True, True
2865         BaseFlangeUndo
2866         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2867         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2868         If verdict = "ok" Then
2869             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2871             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2874             RecordMitigation "baseflange-reverse-direction", True, True
2875             BaseFlangeUndo
2876             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2877             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2878             If verdict = "ok" Then
2879                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2881                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2884                 RecordMitigation "baseflange-modify-reverse", True, True
2885                 BaseFlangeUndo
2886                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2887                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2888                 For Each member In Array("ReverseThickness", "ReverseDirection")
2889                     If verdict = "ok" Then Exit For
2890                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2891                     FlipBuiltBaseFlange CStr(member), tried
2892                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2893                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2894                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2895                         FlipBuiltBaseFlange CStr(member), tried
2896                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2899                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2900                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2904     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2905     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2914     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2916     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2917     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2919     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2921     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2923     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2925     Set profileSketch = doc.SketchManager.ActiveSketch
2926     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2928     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2929     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2930     If IsArray(spanStart) Then
2931         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2932         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2933         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2937         doc.ClearSelection2 True
2938         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2940         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2942         segments = profileSketch.GetSketchSegments()
2943         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2944         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2946         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2948         Set endPoint = profileLine.GetEndPoint2()
2949         Require startPoint, "Converted flange edge has no start point"
2950         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2952         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2954         pb = Array(endPoint.X, endPoint.Y, 0#)
2955         count = 4
    End If
2957     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2958     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2959     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2960     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2961     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2962     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2963     For i = 0 To count - 2
2964         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2965         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2967         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2968         EndEntity
2969         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2972     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2974     doc.SketchManager.InsertSketch True
2975     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal kFactor As Double) As Object
2979     Set flangeEdges(0) = edge
2980     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2981     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#, kFactor)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object, flangeAllowance As Object
2989     ReDim edges(count - 1)
2990     ReDim sketches(count - 1)
2991     For i = 0 To count - 1
2992         Set edges(i) = flangeEdges(i)
2993         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2996     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2997     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2998     edgeList = edges
2999     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
3001     result = flangeData.AddEdges(edgeList, sketchList)
3002     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
3004     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
3006     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
3008     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
3010     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
3012     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
3014     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3016     flangeData.UseDefaultBendAllowance = (kFactor <= 0#)
3017     If kFactor > 0# Then
        ' S02j: the flange's own K-factor (ICustomBendAllowance, SetCustomBendAllowance: both in the 25.5.0 interop, SolidWorks 2017+).
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
3020         Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
3021         Require flangeAllowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
3023         flangeAllowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
3025         flangeAllowance.KFactor = kFactor
    stepLabel = currentIdentity & ": SetCustomBendAllowance"
3027         flangeData.SetCustomBendAllowance flangeAllowance
    End If
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3030     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
3032     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
3034     flangeData.UseDefaultBendRelief = (reliefMode = 0)
3035     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
3037         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
3039         flangeData.UseReliefRatio = (reliefMode = 1)
3040         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
3042             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
3045             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
3047             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
3051     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
3052     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " k_factor=" & NumberList(Array(kFactor)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3054     Set feature = doc.FeatureManager.CreateFeature(flangeData)
3055     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
3057     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
3058     If radius > 0# Or kFactor > 0# Then FlangeBendReadBack feature, radius, kFactor
3059     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
3060         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
3062     Set FlangeFeature = feature
End Function

Private Sub FlangeBendReadBack(ByVal feature As Object, ByVal radius As Double, ByVal kFactor As Double)
    ' S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck.
    Dim readData As Object, readAllowance As Object, readText As String, readFailures As String, readK As Double
    stepLabel = currentIdentity & ": GetDefinition"
3069     Set readData = feature.GetDefinition()
3070     Require readData, "Edge flange feature data unavailable for the bend read-back"
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3072     readText = "edge flange bend read-back: UseDefaultBendRadius=" & CStr(readData.UseDefaultBendRadius) & " BendRadius(mm)=" & NumberList(Array(readData.BendRadius * 1000#))
3073     If radius > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3075         If readData.UseDefaultBendRadius Or Abs(readData.BendRadius - radius) > 0.0000001 Then readFailures = readFailures & " bend radius " & NumberList(Array(readData.BendRadius * 1000#)) & " mm (default " & CStr(readData.UseDefaultBendRadius) & "), wanted " & NumberList(Array(radius * 1000#))
    End If
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
3078     Set readAllowance = readData.GetCustomBendAllowance()
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3080     readText = readText & "; UseDefaultBendAllowance=" & CStr(readData.UseDefaultBendAllowance)
3081     If readAllowance Is Nothing Then
3082         readText = readText & " allowance=unavailable"
    Else
    stepLabel = currentIdentity & ": KFactor"
3085         readK = readAllowance.KFactor
    stepLabel = currentIdentity & ": Type"
3087         readText = readText & " allowance type=" & CStr(readAllowance.Type) & " KFactor=" & NumberList(Array(readK))
    End If
3089     If kFactor > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3091         If readData.UseDefaultBendAllowance Or readAllowance Is Nothing Then
3092             readFailures = readFailures & " K-factor from the default allowance, wanted " & NumberList(Array(kFactor))
        ElseIf readAllowance.Type <> swBendAllowanceKFactor Or Abs(readK - kFactor) > 0.000001 Then
    stepLabel = currentIdentity & ": Type"
3095             readFailures = readFailures & " K-factor " & NumberList(Array(readK)) & " type " & CStr(readAllowance.Type) & ", wanted " & NumberList(Array(kFactor))
        End If
    End If
3098     AppendLog currentFolder, currentIdentity, "option", 0, 0, readText
3099     If Len(readFailures) > 0 Then Err.Raise 5, , "The flange kept" & readFailures & ": " & readText
End Sub

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
3105     If reliefType = swCornerCircularRelief Then
3106         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
3108         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
3110         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
3112         kept = cornerItem.SlotLength
    Else
3114         Exit Sub
    End If
3116     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
3123     lengthMode = probeCandidate
3124     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
3125     MultiEdgeLength = height
3126     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
3127     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
3128     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
3138     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
3140     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3142     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
3143     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
3145     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
3147     reliefError = cornerData.CollectAllCorners(reliefType, corners)
3148     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
3152         RecordMitigation "corner-relief-body-scope", True, True
3153         bodyList = SolidBodies()
3154         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
3155         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
3157         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
3159         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
3160         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
3161         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
3162         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
3164         reliefError = cornerData.CollectAllCorners(reliefType, corners)
3165         If reliefError = swCornerReliefError_InvalidBody Then
3166             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
3168             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
3169             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
3171             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
3173         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
3175     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
3176     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
3177     For index = LBound(corners) To UBound(corners)
3178         Set cornerItem = corners(index)
3179         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
3181             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
3183             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
3185             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
3190     For index = LBound(corners) To UBound(corners)
3191         Set cornerItem = corners(index)
3192         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3195     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
3196     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
3197     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
3207     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3209     b = edge.GetEndVertex().GetPoint()
3210     length = PointDistance(a, b)
3211     If kind = "width" Then
3212         If PointDistance(corner, b) < 0.000000001 Then
3213             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
3215             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
3217         startAt = firstValue: endAt = firstValue + secondValue
    Else
3219         k = 0
3220         For i = 1 To 2
3221             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
3223         If b(k) < a(k) Then
3224             swap = a: a = b: b = swap
        End If
3226         startAt = firstValue: endAt = length - secondValue
    End If
3228     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
3229     For i = 0 To 2
3230         unit(i) = (b(i) - a(i)) / length
3231         startPoint(i) = a(i) + unit(i) * startAt
3232         endPoint(i) = a(i) + unit(i) * endAt
    Next i
3234     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
3241     first = LBound(matrix)
3242     du = pb(0) - pa(0): dv = pb(1) - pa(1)
3243     length = Sqr(du * du + dv * dv)
3244     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
3245     nu = -dv / length: nv = du / length
3246     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
3247     If component * side < 0 Then
3248         nu = -nu: nv = -nv: component = -component
    End If
3250     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
3251     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
3262     candidate = probeCandidate
3263     If Len(candidate) = 0 Then candidate = "reverse-false"
3264     reverseSide = (Right$(candidate, 12) = "reverse-true")
3265     before = MeasuredExtreme(hemAxis, 1)
3266     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
3267     target(0) = x: target(1) = y: target(2) = z
3268     If Left$(candidate, 15) = "edge-other-face" Then
3269         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
3272     doc.ClearSelection2 True
3273     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
3274     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
3276     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
3277     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
3279     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
3280     after = MeasuredExtreme(hemAxis, 1)
3281     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
3282     added = volumeAfter - volumeBefore
3283     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
3284     If added < 0.001 Then
3285         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
3286         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
3288     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
3289     middle = before - thickness * 1000# / 2#
3290     delta = centroid - middle
3291     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
3292     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
3293     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
3294     probeNote = noteText
3295     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
3300     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
3301     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
3302         RecordMitigation "hem-edge-at-flange-top", False, True
3303         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3308     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
3318     matrix = view.ModelToViewTransform.ArrayData
3319     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3320     first = LBound(matrix)
3321     For i = 0 To 5
3322         ones = 0
3323         zeros = 0
3324         For j = 0 To 2
3325             If i < 3 Then
3326                 value = CDbl(matrix(first + 3 * i + j))
            Else
3328                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3330             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3331             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3333         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3335     For i = 0 To 2
3336         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3343     first = LBound(matrix)
3344     For j = 0 To 2
3345         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3347     For i = 0 To 2
3348         For j = 0 To 2
3349             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3352     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3356     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3364     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3369     For i = 0 To 2
3370         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3372     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3378     stored = record(key)
3379     If convert = 0 Then
3380         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3382         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
3393     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
3395     matrix = view.ModelToViewTransform.ArrayData
3396     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
3398     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3399     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3400     Set found = New Collection
3401     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3403         Set curve = entity.GetCurve()
3404         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3406             If curve.IsLine() Then
3407                 Set record = CreateObject("Scripting.Dictionary")
3408                 record("kind") = "line"
3409                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3411                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3413                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3415                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3418                 parameters = curve.CircleParams
3419                 Set record = CreateObject("Scripting.Dictionary")
3420                 record("kind") = "circle"
3421                 Set record("entity") = entity
3422                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3424                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3429     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3430     chosen = -1
3431     For convert = 0 To 1
3432         ok = True
3433         For Each record In found
3434             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3435             If record("kind") = "line" Then
3436                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3439         If ok Then
3440             chosen = convert
3441             Exit For
        End If
    Next convert
3444     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3445     spaceName = IIf(chosen = 0, "model", "view")
3446     For Each record In found
3447         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3448         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3450     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3456     For Each record In records
3457         If record("kind") = "line" Then
3458             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3459                 Set PlanSingle = record
3460                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3469     For Each record In records
3470         If record("kind") = "circle" Then
3471             If NearFlat(record("a"), point) Then
3472                 Set PlanReference = record
3473                 Exit Function
            End If
        End If
    Next record
3477     For Each record In records
3478         If record("kind") = "line" Then
3479             a = record("a")
3480             b = record("b")
3481             runX = b(0) - a(0)
3482             runY = b(1) - a(1)
3483             size = Sqr(runX * runX + runY * runY)
3484             If size > 0.000000001 Then
3485                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3486                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3487                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3488                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3489                         Set PlanReference = record
3490                         Exit Function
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
3502     dx = second(0) - first(0)
3503     dy = second(1) - first(1)
3504     length = Sqr(dx * dx + dy * dy)
3505     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3506     Set lineRecord = PlanSingle(records, first, second)
3507     If Not lineRecord Is Nothing Then
3508         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3510         DimensionPlan.Add lineRecord
3511         Exit Function
    End If
3513     Set one = PlanReference(records, first, dx / length, dy / length)
3514     Set two = PlanReference(records, second, dx / length, dy / length)
3515     If one Is Nothing Or two Is Nothing Then Exit Function
3516     If one Is two Then Exit Function
3517     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3519     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3521     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3525     On Error GoTo Failed
3526     Pick entity, appendSelection, 0
3527     TryPick = True
3528     Exit Function
Failed:
3530     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3537     doc.ClearSelection2 True
3538     If source Is Nothing Then
3539         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3541         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3544         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3546         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3548         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3550     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3552     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3554     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3555         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3557         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3559         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3561         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3562         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3564     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3570     For Each record In plan
3571         If Len(kinds) > 0 Then kinds = kinds & "+"
3572         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3575     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3577     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3579     doc.ClearSelection2 True
3580     Set pickView = view
3581     i = 0
3582     For Each record In plan
3583         If Not TryPick(record("entity"), i > 0) Then
3584             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3586             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3587             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3589         i = i + 1
    Next record
3591     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3593     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3595     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3597     Set display = doc.AddDimension2(textX, textY, 0#)
3598     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3600     Set dimensionValue = display.GetDimension2(0)
3601     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3603     measured = dimensionValue.SystemValue / 0.001
3604     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3606     doc.ClearSelection2 True
3607     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3613     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3615     Set view = drawingInterface.GetFirstView()
3616     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3618         Set display = view.GetFirstDisplayDimension5()
3619         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3621             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3622             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3624             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3626             If seen.Exists(key) Then
3627                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3630                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3633             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3636         Set view = view.GetNextView()
    Loop
3638     For i = LBound(expected) To UBound(expected)
3639         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3641         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3642         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3644             seen.Remove key
        Else
3646             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3650     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3651     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3662     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3664     Set sheetObject = drawingInterface.GetCurrentSheet()
3665     Require sheetObject, "The new drawing has no current sheet"
3666     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3668     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3669     labels = Array("base", "vertical", "beside")
3670     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3671     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3672     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3673     For k = 0 To 2
3674         Set activeView = views(k)
3675         axes(k) = ViewDrop(activeView)
3676         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3678         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3680     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3681     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3682     ReDim expected(UBound(dims))
3683     For index = 0 To UBound(dims)
3684         dimensionItem = dims(index)
3685         expected(index) = CDbl(dimensionItem(0))
3686         chosenView = -1
3687         For k = 0 To 2
3688             If Not cacheDone(k) Then
3689                 Set activeView = views(k)
3690                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3691                 cacheDone(k) = True
            End If
3693             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3694             If Not plan Is Nothing Then
3695                 chosenView = k
3696                 Exit For
            End If
        Next k
3699         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3700         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3702         outline = activeView.GetOutline()
3703         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3704         text = ""
    stepLabel = currentIdentity & ": Count"
3706         For k = 0 To plan.Count - 1
3707             If k > 0 Then text = text & " + "
3708             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3711         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3713     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3720     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3722     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3723     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3725     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3726     If Err.Number = 0 Then SaveFile path
3727     failureNumber = Err.Number
3728     failure = Err.Description
3729     failingStep = stepLabel
3730     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3732     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3733     stepLabel = failingStep
3734     On Error GoTo 0
3735     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3736     stepLabel = currentIdentity & ": DXF file check"
3737     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3739     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3741     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3743     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3748     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3749     Set BreakCornerFeature = NewestFeature()
3750     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3752     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3758     Set FoldedFlatPattern = FindFeature("FlatPattern")
3759     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3761     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3762     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3763     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3775     along = distance: across = distance * Tan(angle)
3776     If wantFlipped Then
3777         wanted = across: other = along
    Else
3779         wanted = along: other = across
    End If
3781     flipBit = wantFlipped
3782     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3784         doc.ClearSelection2 True
3785         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3786         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3788         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3789         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3790         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3792         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3793         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3794         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3795         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3796         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3798         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3800         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3802         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3803         flipBit = Not flipBit
    Next attempt
3805     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3806     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3813     RecordMitigation "fillet3-variable-doc-example", True, True
3814     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3816     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3818         doc.ClearSelection2 True
3819         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3822     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3823     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3834     RecordMitigation "fillet-variable-featuredata", True, True
3835     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3836     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3837     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3839     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3841     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3842     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3844     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3845     Set edgeArray(0) = edge
3846     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3848     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3850     count = filletData.FilletItemsCount
3851     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3853         RecordMitigation "fillet-variable-access-selections", True, True
3854         firstCount = count
3855         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3856         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3858         accessed = filletData.AccessSelections(doc, Nothing)
3859         failureNumber = Err.Number
3860         failure = Err.Description
3861         Err.Clear
3862         On Error GoTo 0
3863         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3867             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3868             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3870         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3872         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3874         count = filletData.FilletItemsCount
3875         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3877             If accessed Then filletData.ReleaseSelectionAccess
3878             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3880         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3883     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3885     Set ends(1) = edge.GetEndVertex()
3886     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3888         Set filletItem = filletData.GetFilletItemAtIndex(index)
3889         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3890         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3892         point = filletItem.GetPoint()
3893         failure = Err.Description
3894         If Err.Number <> 0 Then point = Empty
3895         Err.Clear
3896         On Error GoTo 0
3897         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3898         matched = -1
3899         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3901             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3903         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3904         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3905         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3907         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3910     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3912     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3913     If VariableFilletFeatureData Is Nothing Then
3914         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3916         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3922     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3927     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3928     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3934     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3936     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3937     If Err.Number <> 0 Then
3938         Err.Clear
3939         SelectionDetail = "sel=?"
3940         Exit Function
    End If
3942     For i = 1 To total
3943         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3945         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3954         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3956         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3958     Err.Clear
3959     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3965     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3967     point = vertex.GetPoint()
3968     If Err.Number <> 0 Or Not IsArray(point) Then
3969         Err.Clear
3970         VertexText = "?"
3971         Exit Function
    End If
3973     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3979     ItemKind = "?"
3980     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3982     found = target.GetPoint()
3983     If Err.Number = 0 Then
3984         ItemKind = "V"
3985         Exit Function
    End If
3987     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3989     Set found = target.GetCurve()
3990     If Err.Number = 0 Then ItemKind = "E"
3991     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3997     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3999     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
4000     If Err.Number <> 0 Or filletData Is Nothing Then
4001         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
4002         Err.Clear
4003         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
4006     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
4008     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
4010     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
4012     text = text & " n1=" & CStr(filletData.FilletItemsCount)
4013     Set edgeArray(0) = edge
4014     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
4016     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
4018     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
4020     Set item = filletData.GetFilletItemAtIndex(0)
4021     If item Is Nothing Then
4022         text = text & " item0=none"
    Else
4024         text = text & " item0=" & ItemKind(item)
    End If
4026     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
4027     Err.Clear
4028     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
4033     If Len(steps) > 0 Then steps = steps & " "
4034     If Err.Number <> 0 Then
4035         steps = steps & label & "=ERR"
    Else
4037         steps = steps & label & "=ok"
    End If
4039     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
4048     On Error Resume Next
4049     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4051     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
4052     If Err.Number <> 0 Or varFilletData Is Nothing Then
4053         NoteAdd "def=none " & Left$(Err.Description, 40)
4054         Err.Clear
4055         Exit Function
    End If
4057     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
4059     count = varFilletData.FilletEdgeCount
4060     steps = "ne=" & CStr(count)
4061     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
4063     varFilletData.DefaultRadius = startRadius
4064     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
4066     varFilletData.SetRadius vertex0, startRadius
4067     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
4069     varFilletData.SetRadius vertex1, endRadius
4070     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
4072     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
4074     radius1 = varFilletData.GetRadius(vertex1) * 1000#
4075     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
4076     Err.Clear
4077     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4079     Set created = doc.FeatureManager.CreateFeature(varFilletData)
4080     If Err.Number <> 0 Then
4081         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
4082         Err.Clear
4083         Exit Function
    End If
4085     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
4091     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
4093     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
4095     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4097     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
4098     If Err.Number <> 0 Then
4099         FilletControlPoint = "ERR"
    Else
4101         FilletControlPoint = YesNo(picked)
    End If
4103     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
4113     chosen = probeCandidate
4114     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
4115     middle = (startRadius + endRadius) / 2#
4116     options = 1 Or 4 Or 64 Or 128
4117     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
4118     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
4120     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
4122     Set vertices(1) = edge.GetEndVertex()
4123     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
4124     beforeName = NewestName()
4125     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
4127     doc.ClearSelection2 True
4128     Pick edge, False, 1
4129     If chosen = "createfeature-varfillet-data" Then
4130         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
4132         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
4133         NoteAdd "before call " & SelectionDetail()
4134         pairZero(0) = 0#: pairZero(1) = 0#
4135         zeroPair = pairZero
4136         oneZero(0) = 0#
4137         zeroOne = oneZero
4138         onePoint(0) = middle
4139         pointRadius = onePoint
4140         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
4143                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
4146                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
4149                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
4151                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
4154     If Not feature Is Nothing Then returnText = "feature"
4155     NoteAdd "ret=" & returnText
4156     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
4158         Set newest = NewestFeature()
4159         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
4161             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
4163                 NoteAdd "newest=" & newest.Name
4164                 Set feature = newest
            End If
        End If
    End If
4168     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
4172     If value Then
4173         YesNo = "True"
    Else
4175         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4184     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4186     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4188     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
4189     If selected Or after = before + 1 Then
4190         If Not selected Then
4191             RecordMitigation "feature-select2-false-but-selected", True, True
4192             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
4194         Exit Sub
    End If
4196     If Len(byNameType) > 0 Then
4197         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4199         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4201         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
4202             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
4203             Exit Sub
        End If
    End If
4206     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
4212     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
4213     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4215         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4217         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4219         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
4220         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
4221         If grew = 1 Then
4222             If i > 0 Then
4223                 RecordMitigation "start-point-select-type", True, True
4224                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
4226             SelectStartPoint = CStr(kinds(i))
4227             Exit Function
        End If
    Next i
4230     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
4236     If candidate Is Nothing Then
4237         Set made = NewestFeature()
    Else
4239         Set made = candidate
    End If
4241     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
4243     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
4245     shown = made.Name
4246     For Each piece In Split(LCase$(wanted), "|")
4247         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
4249     If shown = beforeName Or Not found Then
4250         stepLabel = currentIdentity & ": " & apiName
4251         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
4253     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
4258     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
4260     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
4264     If returned Then Exit Sub
4265     RecordMitigation "variable-helix-call-returned-false", False, True
4266     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
4274     Set helixData = helix.GetDefinition()
4275     If helixData Is Nothing Then
4276         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
4277         Exit Sub
    End If
4279     pitchCount = "n/a"
4280     If wantVariable Then
4281         pitchCount = "unreadable"
4282         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
4284         pitchCount = CStr(helixData.PitchCount)
4285         If Err.Number <> 0 Then pitchCount = "unreadable"
4286         Err.Clear
4287         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
4290     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
4292     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
4297     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
4298     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
4300         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
4302     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
4304         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
4306     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
4308         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
4310     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
4311     If wantVariable And IsNumeric(pitchCount) Then
4312         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
4314     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
4321     doc.ClearSelection2 True
4322     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
4323     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
4325     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
4326     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
4327     HelixReadBack made, expected, label, False, 0
4328     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
4337     chosen = probeCandidate
4338     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
4339     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
4341     doc.ClearSelection2 True
4342     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4344         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4346         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
4348         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
4350     beforeName = NewestName()
4351     probeNote = ""
4352     NoteAdd chosen & ": Helixdef " & CStr(defined)
4353     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
4354     If Len(returns) > 0 Then returns = returns & " "
4355     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
4356     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
4358         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
4360         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
4362     For i = 1 To (UBound(regions) + 1) \ 3 - 1
4363         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
4364         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
4366     NoteAdd returns
4367     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
4368     editing = "?"
4369     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4371     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
4372     Err.Clear
4373     On Error GoTo 0
4374     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
4376     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
4377     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
4378     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
4379     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
4380     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
4385     If failed Then
4386         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
4388         HelixReturnText = "-"
    ElseIf CBool(returned) Then
4390         HelixReturnText = "T"
    Else
4392         HelixReturnText = "F"
4393         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
4399     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
4401     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
4402     failed = (Err.Number <> 0)
4403     Err.Clear
4404     On Error GoTo 0
4405     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4410     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4412     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4413     failed = (Err.Number <> 0)
4414     Err.Clear
4415     On Error GoTo 0
4416     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4421     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4423     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4424     failed = (Err.Number <> 0)
4425     Err.Clear
4426     On Error GoTo 0
4427     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4432     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4434     returned = doc.ForceRebuild3(True)
4435     failed = (Err.Number <> 0)
4436     Err.Clear
4437     On Error GoTo 0
4438     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4443     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4452     Set reference = curveFeature.GetSpecificFeature2()
4453     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4455     Set firstEdge = reference.GetFirstSegment()
4456     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4458     Set curveObject = firstEdge.GetCurve()
4459     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4461     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4463     values = curveObject.Evaluate2(startParameter, 1)
4464     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4465     first = LBound(values)
4466     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4467     For i = 0 To 2
4468         helixStart(i) = CDbl(values(first + i))
4469         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4471     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4472     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4473     For i = 0 To 2
4474         helixTangent(i) = helixTangent(i) / length
    Next i
4476     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4483     Set reference = curveFeature.GetSpecificFeature2()
4484     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4486     Set edge = reference.GetFirstSegment()
4487     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4488     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4490         count = reference.GetSegmentCount()
4491         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4493             Set edge = reference.GetNextSegment()
4494             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4497     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4504     helixEndKnown = False
4505     On Error GoTo Unavailable
4506     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4508     Set curveObject = lastEdge.GetCurve()
4509     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4511     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4513     values = curveObject.Evaluate2(endParameter, 1)
4514     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4515     first = LBound(values)
4516     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4517     For i = 0 To 2
4518         helixEnd(i) = CDbl(values(first + i))
4519         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4521     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4522     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4523     For i = 0 To 2
4524         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4526     helixEndKnown = True
4527     Exit Sub
Unavailable:
4529     helixEndKnown = False
4530     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4537     Set edge = CurveEdge(curveFeature, wantEnd)
4538     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4540         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4543         Set vertex = edge.GetStartVertex()
    End If
4545     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4547     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4549     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4551     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4553     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4555     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4556     If wantEnd Then
4557         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4559         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4567     If PlaneHas("path-by-name") Then
4568         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4570         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4573     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4574     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4576         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4578         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4579         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4582         Set reference = curveFeature.GetSpecificFeature2()
4583         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4585         count = reference.GetSegmentCount()
4586         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4588         Set edge = reference.GetFirstSegment()
4589         For i = 1 To count
4590             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4592             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4594             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4596             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4598             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4601         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4602         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4604         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4613     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4615         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4617     SelectSweepPath curveFeature
4618     If PlaneHas("circular-profile") Then
4619         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4621         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4624         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4625         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4627         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4629         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4631         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4633         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4635         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4637         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4640         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4642     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4643         DiagEndFaces
4644         NoteProbe
    End If
4646     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4652     baseName = itemName
4653     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4654     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4659     PlaneBase = ""
4660     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4661     PlaneBase = probeCandidate
4662     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4667     PlaneHas = False
4668     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4673     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4678     For i = LBound(values) To UBound(values)
4679         If i > LBound(values) Then text = text & ","
4680         text = text & NoteNumber(CDbl(values(i)))
    Next i
4682     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4688     first = LBound(matrix)
4689     scaleFactor = CDbl(matrix(first + 12))
4690     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4691     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4692     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4693     For i = 0 To 2
4694         For j = 0 To 2
4695             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4698     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4702     diagLengthKnown = False
4703     diagLength = 0#
4704     diagEdges = 0
4705     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4706     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4714     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4715     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4716     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4717     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4718     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4719     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4720     text = text & " pierce=" & diagPierceText
4721     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4728     diagLengthKnown = False
4729     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4731     Set reference = curveFeature.GetSpecificFeature2()
4732     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4734     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4736     Set edge = reference.GetFirstSegment()
4737     For i = 1 To edgeCount
4738         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4740         Set curve = edge.GetCurve()
4741         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4743         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4745         total = total + curve.GetLength3(lowParameter, highParameter)
4746         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4748         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4750     diagLength = total * 1000#
4751     diagEdges = edgeCount
4752     diagLengthKnown = True
4753     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4755     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4762     diagCentreText = ""
4763     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4765     Set centrePoint = circleSegment.GetCenterPoint2()
4766     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4768     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4770     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4772     sz = centrePoint.Z
4773     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4775     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4776     If Err.Number <> 0 Then GoTo Finish
4777     If Not MatrixUsable(matrix) Then GoTo Finish
4778     model = MatrixInversePoint(matrix, sx, sy, sz)
4779     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4780     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4782     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4788     diagFacesText = ""
4789     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4791     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4792     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4793     For i = LBound(bodies) To UBound(bodies)
4794         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4796         faces = body.GetFaces()
4797         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4798         For j = LBound(faces) To UBound(faces)
4799             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4801             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4803                 box = face.GetBox()
4804                 If Err.Number = 0 And IsArray(box) Then
4805                     first = LBound(box)
4806                     count = count + 1
4807                     If count <= 3 Then
4808                         If Len(text) > 0 Then text = text & ";"
4809                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4812                 Err.Clear
            End If
4814             Err.Clear
        Next j
    Next i
4817     diagFacesText = text
4818     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4820     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4825     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4832     doc.SketchManager.Insert3DSketch True
4833     callInputs = "coordinates(m)=" & NumberList(Array(x, y, z))
4834     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4836     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4837     EndEntity
4838     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4840     doc.SketchManager.Insert3DSketch True
4841     Set sketchFeature = NewestFeature()
4842     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4844     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4846     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4848     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4850     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4858     DiagReset
4859     CurveStart curveFeature
4860     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4861     note = ""
4862     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4863     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4865     CurveEnd curveFeature
4866     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4867     DiagCurveLength curveFeature
4868     chosen = PlaneBase()
4869     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4871     doc.ClearSelection2 True
4872     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4873     first = swRefPlaneReferenceConstraint_Perpendicular
4874     second = swRefPlaneReferenceConstraint_Coincident
4875     If chosen = "origin-on-curve" Then
4876         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4877         second = 0
4878         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4880         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4882         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4884         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4886     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4887     NoteProbe
4888     summary = SelectionSummary()
4889     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4891     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4892     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4893     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4898     If helixStartKnown Then
4899         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4901         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4909     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4911     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4912     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4913     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4914     first = LBound(matrix)
4915     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4916     If dotValue > 1# Then dotValue = 1#
4917     If dotValue < 0.000000000001 Then
4918         angle = 1.5707963267949
    Else
4920         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4922     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4924     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4925     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4926     NoteProbe
4927     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4930         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4931         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4932         If dotValue > 1# Then dotValue = 1#
4933         If dotValue < 0.000000000001 Then
4934             farAngle = 1.5707963267949
        Else
4936             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4938         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4940         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4941             RecordMitigation "profile-plane-through-curve-end", True, True
4942             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4943             For i = 0 To 2
4944                 helixStart(i) = helixEnd(i)
4945                 helixTangent(i) = helixEndTangent(i)
            Next i
4947             localValues = farValues
4948             angle = farAngle
4949             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4952     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4953     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4959     doc.ClearSelection2 True
4960     sketchPlane = "on_plane"
4961     Require planeFeature, "Profile plane was not built"
4962     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4964     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4966     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4971     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4972     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4973     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4980     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4982         diagPierceText = "off"
4983         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4984         Exit Sub
    End If
4986     diagPierceText = "on"
4987     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4991     Set centrePoint = circleSegment.GetCenterPoint2()
4992     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4994     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4996     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4998     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5000     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5002     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
5003     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
5005     doc.SketchAddConstraints "sgATPIERCE"
5006     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
5007     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
5009     doc.ClearSelection2 True
5010     Exit Sub
Skipped:
5012     reason = Err.Description
5013     On Error Resume Next
5014     RecordMitigation "pierce-relation-skipped", True, True
5015     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
5016     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
5018     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
5022     Select Case index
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
        Case 49: DesignId = "S02j"
        Case 50: DesignId = "S03a"
        Case 51: DesignId = "S03b"
        Case 52: DesignId = "S03c"
        Case 53: DesignId = "S03d"
        Case 54: DesignId = "S03e"
        Case 55: DesignId = "S03f"
        Case 56: DesignId = "S04a"
        Case 57: DesignId = "S04b"
        Case 58: DesignId = "S04c"
        Case 59: DesignId = "S04d"
        Case 60: DesignId = "S04e"
        Case 61: DesignId = "S04f"
        Case 62: DesignId = "S04g"
        Case 63: DesignId = "S05a"
        Case 64: DesignId = "S06a"
        Case 65: DesignId = "S06b"
        Case 66: DesignId = "S06c"
        Case 67: DesignId = "S06d"
        Case 68: DesignId = "S07a"
        Case 69: DesignId = "S07b"
        Case 70: DesignId = "S07c"
        Case 71: DesignId = "S13a"
        Case 72: DesignId = "S13b"
        Case 73: DesignId = "S13c"
        Case 74: DesignId = "S13d"
        Case 75: DesignId = "A01a"
        Case 76: DesignId = "A01b"
        Case 77: DesignId = "A01c"
        Case 78: DesignId = "A01d"
        Case 79: DesignId = "A01e"
        Case 80: DesignId = "A02a"
        Case 81: DesignId = "A02b"
        Case 82: DesignId = "A03a"
        Case 83: DesignId = "A03b"
        Case 84: DesignId = "A04a"
        Case 85: DesignId = "A04b"
        Case 86: DesignId = "A05a"
        Case 87: DesignId = "A05b"
        Case 88: DesignId = "A06a"
        Case 89: DesignId = "A06b"
        Case 90: DesignId = "A07a"
        Case 91: DesignId = "A07b"
        Case 92: DesignId = "A08a"
        Case 93: DesignId = "A08b"
        Case 94: DesignId = "A09a"
        Case 95: DesignId = "A09b"
        Case 96: DesignId = "A10a"
        Case 97: DesignId = "A10b"
        Case 98: DesignId = "A11a"
        Case 99: DesignId = "A11b"
        Case 100: DesignId = "A11c"
        Case 101: DesignId = "A12a"
        Case 102: DesignId = "A12b"
        Case 103: DesignId = "A12c"
        Case 104: DesignId = "A13a"
        Case 105: DesignId = "A13b"
        Case 106: DesignId = "A14a"
        Case 107: DesignId = "A14b"
        Case 108: DesignId = "A14c"
        Case 109: DesignId = "A15a"
        Case 110: DesignId = "A15b"
        Case 111: DesignId = "A15c"
        Case 112: DesignId = "A16a"
        Case 113: DesignId = "A16b"
        Case 114: DesignId = "A16c"
        Case 115: DesignId = "A17a"
        Case 116: DesignId = "A17b"
        Case 117: DesignId = "A18a"
        Case 118: DesignId = "A18b"
        Case 119: DesignId = "A18c"
        Case 120: DesignId = "A19a"
        Case 121: DesignId = "A19b"
        Case 122: DesignId = "A19c"
        Case 123: DesignId = "A20a"
        Case 124: DesignId = "A20b"
        Case 125: DesignId = "A20c"
        Case 126: DesignId = "A21a"
        Case 127: DesignId = "A21b"
        Case 128: DesignId = "A21c"
        Case 129: DesignId = "A22a"
        Case 130: DesignId = "A22b"
        Case 131: DesignId = "A23a"
        Case 132: DesignId = "A23b"
        Case 133: DesignId = "A23c"
        Case 134: DesignId = "A25a"
        Case 135: DesignId = "A25b"
        Case 136: DesignId = "A25c"
        Case 137: DesignId = "A25d"
        Case 138: DesignId = "A26a"
        Case 139: DesignId = "A26b"
        Case 140: DesignId = "W01a"
        Case 141: DesignId = "W01b"
        Case 142: DesignId = "W01c"
        Case 143: DesignId = "W01d"
        Case 144: DesignId = "W01e"
        Case 145: DesignId = "W01f"
        Case 146: DesignId = "W01g"
        Case 147: DesignId = "W01h"
        Case 148: DesignId = "D04a"
        Case 149: DesignId = "D05a"
    End Select
End Function

Private Function Unsupported(ByVal index As Long) As String
5177     Select Case index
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
        Case 48: Unsupported = "skipped in SolidWorks, no file needed (its Edge Flange has no Bend Transition; Tangent To Bend is a flange position, S02e): sheetmetal flange bend transition: IEdgeFlangeFeatureData has no bend-transition member (read from the interop: 26 members in sldworks 25.5.0 / SolidWorks 2017, 30 in 32.1.0 / 2024; the four added in 2024 are AngleReference, LockAngle, PerpendicularToFace and NormalToFlangePlane, and none is a bend transition; the others cover relief type, ratio, width and depth only); not mapped"
        Case 49: Unsupported = ""
        Case 50: Unsupported = ""
        Case 51: Unsupported = ""
        Case 52: Unsupported = ""
        Case 53: Unsupported = ""
        Case 54: Unsupported = ""
        Case 55: Unsupported = ""
        Case 56: Unsupported = ""
        Case 57: Unsupported = ""
        Case 58: Unsupported = "skipped in SolidWorks, no file needed (booklet 1.64: SolidWorks has no Double hem type)"
        Case 59: Unsupported = "sheetmetal hem teardrop: CreateDefinition has no hem to create (swFeatureNameID_e has no hem member: its values end at swFmCrossBreak = 86 in swconst 25.5.0 / SolidWorks 2017 and swFmMateController = 127 in 32.1.0 / 2024; swFmBaseFlange = 34 and swFmEdgeFlange = 37 are there, none is a hem), so there is no way to get the PropertyManager defaults the recipe leaves ""as they come"". IHemFeatureData exists in both but only as the data of a hem that is already built (IFeature.GetDefinition). The one creation call, InsertSheetMetalHem2, needs explicit length, gap, angle and radius; not guessed"
        Case 60: Unsupported = "sheetmetal hem rolled: CreateDefinition has no hem to create (swFeatureNameID_e has no hem member: its values end at swFmCrossBreak = 86 in swconst 25.5.0 / SolidWorks 2017 and swFmMateController = 127 in 32.1.0 / 2024; swFmBaseFlange = 34 and swFmEdgeFlange = 37 are there, none is a hem), so there is no way to get the PropertyManager defaults the recipe leaves ""as they come"". IHemFeatureData exists in both but only as the data of a hem that is already built (IFeature.GetDefinition). The one creation call, InsertSheetMetalHem2, needs explicit length, gap, angle and radius; not guessed"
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
        Case 107: Unsupported = ""
        Case 108: Unsupported = ""
        Case 109: Unsupported = ""
        Case 110: Unsupported = ""
        Case 111: Unsupported = ""
        Case 112: Unsupported = ""
        Case 113: Unsupported = ""
        Case 114: Unsupported = ""
        Case 115: Unsupported = ""
        Case 116: Unsupported = ""
        Case 117: Unsupported = ""
        Case 118: Unsupported = ""
        Case 119: Unsupported = ""
        Case 120: Unsupported = ""
        Case 121: Unsupported = ""
        Case 122: Unsupported = ""
        Case 123: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: MirrorComponents3)"
        Case 124: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: MirrorComponents3)"
        Case 125: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: MirrorComponents3)"
        Case 126: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: linear pattern of a subassembly)"
        Case 127: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: linear pattern of a subassembly)"
        Case 128: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: linear pattern of a subassembly)"
        Case 129: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: circular pattern of a subassembly)"
        Case 130: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: circular pattern of a subassembly)"
        Case 131: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: make virtual and source edit)"
        Case 132: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: make virtual and source edit)"
        Case 133: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: make virtual and source edit)"
        Case 134: Unsupported = ""
        Case 135: Unsupported = ""
        Case 136: Unsupported = ""
        Case 137: Unsupported = ""
        Case 138: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: part configurations)"
        Case 139: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: part configurations)"
        Case 140: Unsupported = ""
        Case 141: Unsupported = ""
        Case 142: Unsupported = ""
        Case 143: Unsupported = ""
        Case 144: Unsupported = ""
        Case 145: Unsupported = ""
        Case 146: Unsupported = ""
        Case 147: Unsupported = ""
        Case 148: Unsupported = ""
        Case 149: Unsupported = ""
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
5332     Select Case index
        Case 50: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 51: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 52: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 53: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 54: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 55: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
        Case 63: If major < 30 Then VersionGate = "sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision " & CStr(major)
    End Select
End Function

Private Sub BuildDesign(ByVal index As Long)
5344     Select Case index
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
        Case 107: Build107
        Case 108: Build108
        Case 109: Build109
        Case 110: Build110
        Case 111: Build111
        Case 112: Build112
        Case 113: Build113
        Case 114: Build114
        Case 115: Build115
        Case 116: Build116
        Case 117: Build117
        Case 118: Build118
        Case 119: Build119
        Case 120: Build120
        Case 121: Build121
        Case 122: Build122
        Case 123: Build123
        Case 124: Build124
        Case 125: Build125
        Case 126: Build126
        Case 127: Build127
        Case 128: Build128
        Case 129: Build129
        Case 130: Build130
        Case 131: Build131
        Case 132: Build132
        Case 133: Build133
        Case 134: Build134
        Case 135: Build135
        Case 136: Build136
        Case 137: Build137
        Case 138: Build138
        Case 139: Build139
        Case 140: Build140
        Case 141: Build141
        Case 142: Build142
        Case 143: Build143
        Case 144: Build144
        Case 145: Build145
        Case 146: Build146
        Case 147: Build147
        Case 148: Build148
        Case 149: Build149
    End Select
End Sub

Private Sub VerifyDesign(ByVal index As Long)
5499     checkFailures = ""
5500     checkReport = ""
5501     Select Case index
        Case 0
5503             ExpectVolume 6000.0#
5504             ExpectBound 0, -1, -10.0#
5505             ExpectBound 1, -1, -15.0#
5506             ExpectBound 2, -1, 0.0#
5507             ExpectBound 0, 1, 10.0#
5508             ExpectBound 1, 1, 15.0#
5509             ExpectBound 2, 1, 10.0#
        Case 1
5511             ExpectVolume 7200.0#
5512             ExpectBound 0, -1, -10.0#
5513             ExpectBound 1, -1, -15.0#
5514             ExpectBound 2, -1, 0.0#
5515             ExpectBound 0, 1, 10.0#
5516             ExpectBound 1, 1, 15.0#
5517             ExpectBound 2, 1, 12.0#
        Case 2
5519             ExpectVolume 62831.85#
5520             ExpectBound 0, -1, -30.0#
5521             ExpectBound 1, -1, -30.0#
5522             ExpectBound 2, -1, 0.0#
5523             ExpectBound 0, 1, 30.0#
5524             ExpectBound 1, 1, 30.0#
5525             ExpectBound 2, 1, 40.0#
        Case 3
5527             ExpectVolume 47123.89#
5528             ExpectBound 2, -1, 0.0#
5529             ExpectBound 2, 1, 40.0#
        Case 4
5531             ExpectVolume 5803.65#
5532             ExpectBound 0, -1, -10.0#
5533             ExpectBound 1, -1, -15.0#
5534             ExpectBound 2, -1, 0.0#
5535             ExpectBound 0, 1, 10.0#
5536             ExpectBound 1, 1, 15.0#
5537             ExpectBound 2, 1, 10.0#
        Case 5
5539             ExpectVolume 5671.7#
5540             ExpectBound 0, -1, -10.0#
5541             ExpectBound 1, -1, -15.0#
5542             ExpectBound 2, -1, 0.0#
5543             ExpectBound 0, 1, 10.0#
5544             ExpectBound 1, 1, 15.0#
5545             ExpectBound 2, 1, 10.0#
        Case 6
5547             ExpectVolume 5991.42#
5548             ExpectBound 0, -1, -10.0#
5549             ExpectBound 1, -1, -15.0#
5550             ExpectBound 2, -1, 0.0#
5551             ExpectBound 0, 1, 10.0#
5552             ExpectBound 1, 1, 15.0#
5553             ExpectBound 2, 1, 10.0#
        Case 7
5555             ExpectVolume 5980.69#
5556             ExpectBound 0, -1, -10.0#
5557             ExpectBound 1, -1, -15.0#
5558             ExpectBound 2, -1, 0.0#
5559             ExpectBound 0, 1, 10.0#
5560             ExpectBound 1, 1, 15.0#
5561             ExpectBound 2, 1, 10.0#
        Case 8
5563             ExpectVolume 5982.83#
5564             ExpectBound 0, -1, -10.0#
5565             ExpectBound 1, -1, -15.0#
5566             ExpectBound 2, -1, 0.0#
5567             ExpectBound 0, 1, 10.0#
5568             ExpectBound 1, 1, 15.0#
5569             ExpectBound 2, 1, 10.0#
        Case 9
5571             ExpectBound 0, -1, -10.0#
5572             ExpectBound 1, -1, -15.0#
5573             ExpectBound 2, -1, 0.0#
5574             ExpectBound 0, 1, 10.0#
5575             ExpectBound 1, 1, 15.0#
5576             ExpectBound 2, 1, 10.0#
        Case 10
5578             ExpectBound 0, -1, -10.0#
5579             ExpectBound 1, -1, -15.0#
5580             ExpectBound 2, -1, 0.0#
5581             ExpectBound 0, 1, 10.0#
5582             ExpectBound 1, 1, 15.0#
5583             ExpectBound 2, 1, 10.0#
        Case 11
5585             ExpectVolume 5990.0#
5586             ExpectBound 0, -1, -10.0#
5587             ExpectBound 1, -1, -15.0#
5588             ExpectBound 2, -1, 0.0#
5589             ExpectBound 0, 1, 10.0#
5590             ExpectBound 1, 1, 15.0#
5591             ExpectBound 2, 1, 10.0#
        Case 12
5593             ExpectVolume 5977.5#
5594             ExpectBound 0, -1, -10.0#
5595             ExpectBound 1, -1, -15.0#
5596             ExpectBound 2, -1, 0.0#
5597             ExpectBound 0, 1, 10.0#
5598             ExpectBound 1, 1, 15.0#
5599             ExpectBound 2, 1, 10.0#
        Case 13
5601             ExpectVolume 5980.0#
5602             ExpectBound 0, -1, -10.0#
5603             ExpectBound 1, -1, -15.0#
5604             ExpectBound 2, -1, 0.0#
5605             ExpectBound 0, 1, 10.0#
5606             ExpectBound 1, 1, 15.0#
5607             ExpectBound 2, 1, 10.0#
        Case 14
5609             ExpectVolume 5980.0#
5610             ExpectBound 0, -1, -10.0#
5611             ExpectBound 1, -1, -15.0#
5612             ExpectBound 2, -1, 0.0#
5613             ExpectBound 0, 1, 10.0#
5614             ExpectBound 1, 1, 15.0#
5615             ExpectBound 2, 1, 10.0#
        Case 15
5617             ExpectVolume 5976.91#
5618             ExpectBound 0, -1, -10.0#
5619             ExpectBound 1, -1, -15.0#
5620             ExpectBound 2, -1, 0.0#
5621             ExpectBound 0, 1, 10.0#
5622             ExpectBound 1, 1, 15.0#
5623             ExpectBound 2, 1, 10.0#
        Case 16
5625             ExpectVolume 5976.91#
5626             ExpectBound 0, -1, -10.0#
5627             ExpectBound 1, -1, -15.0#
5628             ExpectBound 2, -1, 0.0#
5629             ExpectBound 0, 1, 10.0#
5630             ExpectBound 1, 1, 15.0#
5631             ExpectBound 2, 1, 10.0#
        Case 17
5633             ExpectVolume 2098.5#
5634             ExpectBound 0, -1, -10.0#
5635             ExpectBound 1, -1, -15.0#
5636             ExpectBound 2, -1, 0.0#
5637             ExpectBound 0, 1, 10.0#
5638             ExpectBound 1, 1, 15.0#
5639             ExpectBound 2, 1, 10.0#
        Case 18
5641             ExpectVolume 2672.0#
5642             ExpectBound 0, -1, -10.0#
5643             ExpectBound 1, -1, -15.0#
5644             ExpectBound 2, -1, 0.0#
5645             ExpectBound 0, 1, 10.0#
5646             ExpectBound 1, 1, 15.0#
5647             ExpectBound 2, 1, 10.0#
        Case 19
5649             ExpectVolume 11623.01#
5650             ExpectBound 0, -1, 0.0#
5651             ExpectBound 1, -1, 0.0#
5652             ExpectBound 2, -1, 0.0#
5653             ExpectBound 0, 1, 60.0#
5654             ExpectBound 1, 1, 40.0#
5655             ExpectBound 2, 1, 5.0#
        Case 20
5657             ExpectVolume 11497.35#
5658             ExpectBound 0, -1, 0.0#
5659             ExpectBound 1, -1, 0.0#
5660             ExpectBound 2, -1, 0.0#
5661             ExpectBound 0, 1, 60.0#
5662             ExpectBound 1, 1, 40.0#
5663             ExpectBound 2, 1, 5.0#
        Case 21
5665             ExpectVolume 13288.94#
5666             ExpectBound 0, -1, -30.0#
5667             ExpectBound 1, -1, -30.0#
5668             ExpectBound 2, -1, 0.0#
5669             ExpectBound 0, 1, 30.0#
5670             ExpectBound 1, 1, 30.0#
5671             ExpectBound 2, 1, 5.0#
        Case 22
5673             ExpectVolume 13006.19#
5674             ExpectBound 0, -1, -30.0#
5675             ExpectBound 1, -1, -30.0#
5676             ExpectBound 2, -1, 0.0#
5677             ExpectBound 0, 1, 30.0#
5678             ExpectBound 1, 1, 30.0#
5679             ExpectBound 2, 1, 5.0#
        Case 23
5681             ExpectVolume 6250.0#
5682             ExpectBound 0, -1, -10.0#
5683             ExpectBound 1, -1, -20.0#
5684             ExpectBound 2, -1, 0.0#
5685             ExpectBound 0, 1, 10.0#
5686             ExpectBound 1, 1, 20.0#
5687             ExpectBound 2, 1, 10.0#
        Case 24
5689             ExpectVolume 6300.0#
5690             ExpectBound 0, -1, -10.0#
5691             ExpectBound 1, -1, -20.0#
5692             ExpectBound 2, -1, 0.0#
5693             ExpectBound 0, 1, 10.0#
5694             ExpectBound 1, 1, 20.0#
5695             ExpectBound 2, 1, 10.0#
        Case 25
5697             ExpectVolume 825.71#
        Case 26
5699             ExpectVolume 1290.17#
        Case 27
5701             ExpectBound 0, -1, -10.0#
5702             ExpectBound 1, -1, -10.0#
5703             ExpectBound 2, -1, 0.0#
5704             ExpectBound 0, 1, 10.0#
5705             ExpectBound 1, 1, 10.0#
5706             ExpectBound 2, 1, 30.0#
        Case 28
5708             ExpectBound 0, -1, -10.0#
5709             ExpectBound 1, -1, -10.0#
5710             ExpectBound 2, -1, 0.0#
5711             ExpectBound 0, 1, 10.0#
5712             ExpectBound 1, 1, 10.0#
5713             ExpectBound 2, 1, 40.0#
        Case 29
5715             ExpectVolume 6000.0#
5716             ExpectSize 0, 20.0#
5717             ExpectSize 1, 30.0#
5718             ExpectSize 2, 10.0#
        Case 30
5720             ExpectVolume 9375.0#
5721             ExpectSize 0, 25.0#
5722             ExpectSize 1, 30.0#
5723             ExpectSize 2, 12.5#
        Case 31
5725             ExpectVolume 392.7#
5726             ExpectBound 0, -1, -5.0#
5727             ExpectBound 1, -1, -5.0#
5728             ExpectBound 2, -1, 15.0#
5729             ExpectBound 0, 1, 5.0#
5730             ExpectBound 1, 1, 5.0#
5731             ExpectBound 2, 1, 20.0#
        Case 32
5733             ExpectVolume 392.7#
5734             ExpectBound 0, -1, -5.0#
5735             ExpectBound 1, -1, -5.0#
5736             ExpectBound 2, -1, 20.0#
5737             ExpectBound 0, 1, 5.0#
5738             ExpectBound 1, 1, 5.0#
5739             ExpectBound 2, 1, 25.0#
        Case 33
5741             ExpectVolume 299.43#
        Case 34
5743             ExpectVolume 318.09#
        Case 35
5745             ExpectVolume 6000.0#
5746             ExpectBound 0, -1, -10.0#
5747             ExpectBound 1, -1, -15.0#
5748             ExpectBound 2, -1, 0.0#
5749             ExpectBound 0, 1, 10.0#
5750             ExpectBound 1, 1, 15.0#
5751             ExpectBound 2, 1, 10.0#
        Case 36
5753             ExpectVolume 6000.0#
5754             ExpectBound 0, -1, -10.0#
5755             ExpectBound 1, -1, -15.0#
5756             ExpectBound 2, -1, 0.0#
5757             ExpectBound 0, 1, 10.0#
5758             ExpectBound 1, 1, 15.0#
5759             ExpectBound 2, 1, 10.0#
        Case 37
5761             ExpectVolume 392.7#
5762             ExpectSize 0, 5.0#
5763             ExpectSize 1, 5.0#
5764             ExpectSize 2, 20.0#
        Case 38
5766             ExpectVolume 12000.0#
5767             ExpectBound 0, -1, 0.0#
5768             ExpectBound 1, -1, 0.0#
5769             ExpectBound 2, -1, 0.0#
5770             ExpectBound 0, 1, 100.0#
5771             ExpectBound 1, 1, 60.0#
5772             ExpectBound 2, 1, 2.0#
5773             ExpectSheet "bend_radius", 1.0#
5774             ExpectSheet "k_factor", 0.44#
5775             ExpectSheet "thickness", 2.0#
        Case 39
5777             ExpectVolume 15000.0#
5778             ExpectBound 0, -1, 0.0#
5779             ExpectBound 1, -1, 0.0#
5780             ExpectBound 2, -1, 0.0#
5781             ExpectBound 0, 1, 100.0#
5782             ExpectBound 1, 1, 60.0#
5783             ExpectBound 2, 1, 2.5#
5784             ExpectSheet "bend_radius", 1.0#
5785             ExpectSheet "k_factor", 0.44#
5786             ExpectSheet "thickness", 2.5#
        Case 40
5788             ExpectVolume 15428.32#
5789             ExpectBound 0, -1, 0.0#
5790             ExpectBound 1, -1, 0.0#
5791             ExpectBound 2, -1, 0.0#
5792             ExpectBound 0, 1, 100.0#
5793             ExpectBound 2, 1, 20.0#
5794             ExpectSheet "bend_radius", 1.0#
5795             ExpectSheet "k_factor", 0.44#
5796             ExpectSheet "thickness", 2.0#
        Case 41
5798             ExpectVolume 16428.32#
5799             ExpectBound 0, -1, 0.0#
5800             ExpectBound 1, -1, 0.0#
5801             ExpectBound 2, -1, 0.0#
5802             ExpectBound 0, 1, 100.0#
5803             ExpectBound 2, 1, 25.0#
5804             ExpectSheet "bend_radius", 1.0#
5805             ExpectSheet "k_factor", 0.44#
5806             ExpectSheet "thickness", 2.0#
        Case 42
5808             ExpectSheet "bend_radius", 1.0#
5809             ExpectSheet "k_factor", 0.44#
5810             ExpectSheet "thickness", 2.0#
        Case 43
5812             ExpectSheet "bend_radius", 1.0#
5813             ExpectSheet "k_factor", 0.44#
5814             ExpectSheet "thickness", 2.0#
        Case 44
5816             ExpectSheet "bend_radius", 1.0#
5817             ExpectSheet "k_factor", 0.44#
5818             ExpectSheet "thickness", 2.0#
        Case 45
5820             ExpectBound 0, -1, 0.0#
5821             ExpectBound 1, -1, 0.0#
5822             ExpectBound 2, -1, 0.0#
5823             ExpectBound 0, 1, 100.0#
5824             ExpectBound 2, 1, 20.0#
5825             ExpectSheet "bend_radius", 1.0#
5826             ExpectSheet "k_factor", 0.44#
5827             ExpectSheet "thickness", 2.0#
        Case 46
5829             ExpectBound 0, -1, 0.0#
5830             ExpectBound 1, -1, 0.0#
5831             ExpectBound 2, -1, 0.0#
5832             ExpectBound 0, 1, 100.0#
5833             ExpectBound 2, 1, 20.0#
5834             ExpectSheet "bend_radius", 1.0#
5835             ExpectSheet "k_factor", 0.44#
5836             ExpectSheet "thickness", 2.0#
        Case 47
5838             ExpectVolume 15428.32#
5839             ExpectBound 0, -1, 0.0#
5840             ExpectBound 1, -1, 0.0#
5841             ExpectBound 2, -1, 0.0#
5842             ExpectBound 0, 1, 100.0#
5843             ExpectBound 2, 1, 20.0#
5844             ExpectSheet "bend_radius", 1.0#
5845             ExpectSheet "k_factor", 0.44#
5846             ExpectSheet "thickness", 2.0#
        Case 49
5848             ExpectVolume 15342.48#
5849             ExpectBound 0, -1, 0.0#
5850             ExpectBound 1, -1, 0.0#
5851             ExpectBound 2, -1, 0.0#
5852             ExpectBound 0, 1, 100.0#
5853             ExpectBound 2, 1, 20.0#
5854             ExpectSheet "bend_radius", 2.0#
5855             ExpectSheet "k_factor", 0.3#
5856             ExpectSheet "thickness", 2.0#
        Case 50
5858             ExpectBound 0, -1, 0.0#
5859             ExpectBound 1, -1, 0.0#
5860             ExpectBound 2, -1, 0.0#
5861             ExpectBound 2, 1, 20.0#
5862             ExpectSheet "bend_radius", 1.0#
5863             ExpectSheet "k_factor", 0.44#
5864             ExpectSheet "thickness", 2.0#
        Case 51
5866             ExpectBound 0, -1, 0.0#
5867             ExpectBound 1, -1, 0.0#
5868             ExpectBound 2, -1, 0.0#
5869             ExpectBound 2, 1, 20.0#
5870             ExpectSheet "bend_radius", 1.0#
5871             ExpectSheet "k_factor", 0.44#
5872             ExpectSheet "thickness", 2.0#
        Case 52
5874             ExpectBound 0, -1, 0.0#
5875             ExpectBound 1, -1, 0.0#
5876             ExpectBound 2, -1, 0.0#
5877             ExpectBound 2, 1, 20.0#
5878             ExpectSheet "bend_radius", 1.0#
5879             ExpectSheet "k_factor", 0.44#
5880             ExpectSheet "thickness", 2.0#
        Case 53
5882             ExpectBound 0, -1, 0.0#
5883             ExpectBound 1, -1, 0.0#
5884             ExpectBound 2, -1, 0.0#
5885             ExpectBound 2, 1, 20.0#
5886             ExpectSheet "bend_radius", 1.0#
5887             ExpectSheet "k_factor", 0.44#
5888             ExpectSheet "thickness", 2.0#
        Case 54
5890             ExpectBound 0, -1, 0.0#
5891             ExpectBound 1, -1, 0.0#
5892             ExpectBound 2, -1, 0.0#
5893             ExpectBound 2, 1, 20.0#
5894             ExpectSheet "bend_radius", 1.0#
5895             ExpectSheet "k_factor", 0.44#
5896             ExpectSheet "thickness", 2.0#
        Case 55
5898             ExpectBound 0, -1, 0.0#
5899             ExpectBound 1, -1, 0.0#
5900             ExpectBound 2, -1, 0.0#
5901             ExpectBound 2, 1, 20.0#
5902             ExpectSheet "bend_radius", 1.0#
5903             ExpectSheet "k_factor", 0.44#
5904             ExpectSheet "thickness", 2.0#
        Case 56
5906             ExpectVolume 16970.8#
5907             ExpectSheet "bend_radius", 1.0#
5908             ExpectSheet "k_factor", 0.44#
5909             ExpectSheet "thickness", 2.0#
        Case 57
5911             ExpectVolume 17027.88#
5912             ExpectSheet "bend_radius", 1.0#
5913             ExpectSheet "k_factor", 0.44#
5914             ExpectSheet "thickness", 2.0#
        Case 61
5916             ExpectVolume 16970.8#
5917             ExpectSheet "bend_radius", 1.0#
5918             ExpectSheet "k_factor", 0.44#
5919             ExpectSheet "thickness", 2.0#
        Case 62
5921             ExpectSheet "bend_radius", 1.0#
5922             ExpectSheet "k_factor", 0.44#
5923             ExpectSheet "thickness", 2.0#
        Case 63
5925             ExpectBound 0, -1, 0.0#
5926             ExpectBound 1, -1, 0.0#
5927             ExpectBound 2, -1, 0.0#
5928             ExpectBound 2, 1, 20.0#
5929             ExpectSheet "bend_radius", 1.0#
5930             ExpectSheet "k_factor", 0.44#
5931             ExpectSheet "thickness", 2.0#
        Case 64
5933             ExpectVolume 15428.32#
5934             ExpectSheet "bend_radius", 1.0#
5935             ExpectSheet "k_factor", 0.44#
5936             ExpectSheet "thickness", 2.0#
        Case 65
5938             ExpectVolume 15428.32#
5939             ExpectSheet "bend_radius", 1.0#
5940             ExpectSheet "k_factor", 0.44#
5941             ExpectSheet "thickness", 2.0#
        Case 66
5943             ExpectVolume 15428.32#
5944             ExpectSheet "bend_radius", 1.0#
5945             ExpectSheet "k_factor", 0.44#
5946             ExpectSheet "thickness", 2.0#
        Case 67
5948             ExpectVolume 15428.32#
5949             ExpectSheet "bend_radius", 1.0#
5950             ExpectSheet "k_factor", 0.44#
5951             ExpectSheet "thickness", 2.0#
        Case 68
5953             ExpectVolume 11996.14#
5954             ExpectBound 0, -1, 0.0#
5955             ExpectBound 1, -1, 0.0#
5956             ExpectBound 2, -1, 0.0#
5957             ExpectBound 0, 1, 100.0#
5958             ExpectBound 1, 1, 60.0#
5959             ExpectBound 2, 1, 2.0#
5960             ExpectSheet "bend_radius", 1.0#
5961             ExpectSheet "k_factor", 0.44#
5962             ExpectSheet "thickness", 2.0#
        Case 69
5964             ExpectVolume 11989.27#
5965             ExpectBound 0, -1, 0.0#
5966             ExpectBound 1, -1, 0.0#
5967             ExpectBound 2, -1, 0.0#
5968             ExpectBound 0, 1, 100.0#
5969             ExpectBound 1, 1, 60.0#
5970             ExpectBound 2, 1, 2.0#
5971             ExpectSheet "bend_radius", 1.0#
5972             ExpectSheet "k_factor", 0.44#
5973             ExpectSheet "thickness", 2.0#
        Case 70
5975             ExpectVolume 11984.55#
5976             ExpectBound 0, -1, 0.0#
5977             ExpectBound 1, -1, 0.0#
5978             ExpectBound 2, -1, 0.0#
5979             ExpectBound 0, 1, 100.0#
5980             ExpectBound 1, 1, 60.0#
5981             ExpectBound 2, 1, 2.0#
5982             ExpectSheet "bend_radius", 1.0#
5983             ExpectSheet "k_factor", 0.44#
5984             ExpectSheet "thickness", 2.0#
        Case 71
5986             ExpectVolume 11943.45#
5987             ExpectBound 0, -1, 0.0#
5988             ExpectBound 1, -1, 0.0#
5989             ExpectBound 2, -1, 0.0#
5990             ExpectBound 0, 1, 100.0#
5991             ExpectBound 1, 1, 60.0#
5992             ExpectBound 2, 1, 2.0#
5993             ExpectSheet "bend_radius", 1.0#
5994             ExpectSheet "k_factor", 0.44#
5995             ExpectSheet "thickness", 2.0#
        Case 72
5997             ExpectVolume 11830.35#
5998             ExpectBound 0, -1, 0.0#
5999             ExpectBound 1, -1, 0.0#
6000             ExpectBound 2, -1, 0.0#
6001             ExpectBound 0, 1, 100.0#
6002             ExpectBound 1, 1, 60.0#
6003             ExpectBound 2, 1, 2.0#
6004             ExpectSheet "bend_radius", 1.0#
6005             ExpectSheet "k_factor", 0.44#
6006             ExpectSheet "thickness", 2.0#
        Case 73
6008             ExpectVolume 11660.71#
6009             ExpectBound 0, -1, 0.0#
6010             ExpectBound 1, -1, 0.0#
6011             ExpectBound 2, -1, 0.0#
6012             ExpectBound 0, 1, 100.0#
6013             ExpectBound 1, 1, 60.0#
6014             ExpectBound 2, 1, 2.0#
6015             ExpectSheet "bend_radius", 1.0#
6016             ExpectSheet "k_factor", 0.44#
6017             ExpectSheet "thickness", 2.0#
        Case 74
6019             ExpectVolume 11660.71#
6020             ExpectBound 0, -1, 0.0#
6021             ExpectBound 1, -1, 0.0#
6022             ExpectBound 2, -1, 0.0#
6023             ExpectBound 0, 1, 100.0#
6024             ExpectBound 1, 1, 60.0#
6025             ExpectBound 2, 1, 2.0#
6026             ExpectSheet "bend_radius", 1.0#
6027             ExpectSheet "k_factor", 0.44#
6028             ExpectSheet "thickness", 2.0#
        Case 140
6030             ExpectVolume 791.888#
6031             ExpectBound 0, -1, -11.0#
6032             ExpectBound 1, -1, -0.997#
6033             ExpectBound 2, -1, -11.0#
6034             ExpectBound 0, 1, 11.0#
6035             ExpectBound 1, 1, 20.997#
6036             ExpectBound 2, 1, 11.0#
        Case 141
6038             ExpectVolume 791.888#
6039             ExpectBound 0, -1, -11.0#
6040             ExpectBound 1, -1, -20.997#
6041             ExpectBound 2, -1, -11.0#
6042             ExpectBound 0, 1, 11.0#
6043             ExpectBound 1, 1, 0.997#
6044             ExpectBound 2, 1, 11.0#
        Case 142
6046             ExpectVolume 791.888#
6047             ExpectBound 0, -1, -11.0#
6048             ExpectBound 1, -1, -0.997#
6049             ExpectBound 2, -1, -11.0#
6050             ExpectBound 0, 1, 11.0#
6051             ExpectBound 1, 1, 20.997#
6052             ExpectBound 2, 1, 11.0#
        Case 143
6054             ExpectVolume 791.888#
6055             ExpectBound 0, -1, -11.0#
6056             ExpectBound 1, -1, -0.997#
6057             ExpectBound 2, -1, -11.0#
6058             ExpectBound 0, 1, 11.0#
6059             ExpectBound 1, 1, 20.997#
6060             ExpectBound 2, 1, 11.0#
        Case 144
6062             ExpectVolume 791.888#
6063             ExpectBound 0, -1, -11.0#
6064             ExpectBound 1, -1, -0.997#
6065             ExpectBound 2, -1, -11.0#
6066             ExpectBound 0, 1, 11.0#
6067             ExpectBound 1, 1, 20.997#
6068             ExpectBound 2, 1, 11.0#
        Case 145
6070             ExpectVolume 1580.51#
6071             ExpectBound 1, -1, -1.0#
6072             ExpectBound 1, 1, 1.0#
6073             ExpectSize 0, 57.023#
6074             ExpectSize 1, 2.0#
6075             ExpectSize 2, 59.512#
        Case 146
6077             ExpectBound 1, -1, -0.997#
6078             ExpectBound 1, 1, 20.998#
6079             ExpectSize 0, 28.173#
6080             ExpectSize 1, 21.995#
6081             ExpectSize 2, 28.612#
        Case 147
6083             ExpectBound 0, -1, -11.0#
6084             ExpectBound 1, -1, -0.997#
6085             ExpectBound 2, -1, -11.0#
6086             ExpectBound 0, 1, 11.0#
6087             ExpectBound 2, 1, 11.0#
        Case 148
6089             ExpectVolume 9608.63#
6090             ExpectBound 0, -1, 0.0#
6091             ExpectBound 1, -1, 0.0#
6092             ExpectBound 2, -1, 0.0#
6093             ExpectBound 0, 1, 40.0#
6094             ExpectBound 1, 1, 30.0#
6095             ExpectBound 2, 1, 30.0#
    End Select
6097     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
6101     Select Case index
        Case 9: CandidateCount = 4
        Case 10: CandidateCount = 4
        Case 50: CandidateCount = 4
        Case 51: CandidateCount = 4
        Case 52: CandidateCount = 4
        Case 53: CandidateCount = 4
        Case 54: CandidateCount = 4
        Case 55: CandidateCount = 4
        Case 56: CandidateCount = 4
        Case 57: CandidateCount = 4
        Case 61: CandidateCount = 4
        Case 62: CandidateCount = 4
        Case 63: CandidateCount = 4
        Case 87: CandidateCount = 5
        Case 140: CandidateCount = 9
        Case 141: CandidateCount = 9
        Case 142: CandidateCount = 9
        Case 143: CandidateCount = 9
        Case 144: CandidateCount = 9
        Case 145: CandidateCount = 9
        Case 146: CandidateCount = 9
        Case 147: CandidateCount = 3
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
6128     Select Case index
        Case 9
6130             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6131             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6132             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6133             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
6135             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6136             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6137             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6138             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 50
6140             If number = 1 Then CandidateName = "length-less-thickness"
6141             If number = 2 Then CandidateName = "profile-less-thickness"
6142             If number = 3 Then CandidateName = "offset-less-thickness"
6143             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
6145             If number = 1 Then CandidateName = "length-less-thickness"
6146             If number = 2 Then CandidateName = "profile-less-thickness"
6147             If number = 3 Then CandidateName = "offset-less-thickness"
6148             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
6150             If number = 1 Then CandidateName = "length-less-thickness"
6151             If number = 2 Then CandidateName = "profile-less-thickness"
6152             If number = 3 Then CandidateName = "offset-less-thickness"
6153             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
6155             If number = 1 Then CandidateName = "length-less-thickness"
6156             If number = 2 Then CandidateName = "profile-less-thickness"
6157             If number = 3 Then CandidateName = "offset-less-thickness"
6158             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
6160             If number = 1 Then CandidateName = "length-less-thickness"
6161             If number = 2 Then CandidateName = "profile-less-thickness"
6162             If number = 3 Then CandidateName = "offset-less-thickness"
6163             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
6165             If number = 1 Then CandidateName = "length-less-thickness"
6166             If number = 2 Then CandidateName = "profile-less-thickness"
6167             If number = 3 Then CandidateName = "offset-less-thickness"
6168             If number = 4 Then CandidateName = "unchanged-length"
        Case 56
6170             If number = 1 Then CandidateName = "reverse-false"
6171             If number = 2 Then CandidateName = "reverse-true"
6172             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6173             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 57
6175             If number = 1 Then CandidateName = "reverse-false"
6176             If number = 2 Then CandidateName = "reverse-true"
6177             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6178             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
6180             If number = 1 Then CandidateName = "reverse-false"
6181             If number = 2 Then CandidateName = "reverse-true"
6182             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6183             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
6185             If number = 1 Then CandidateName = "reverse-false"
6186             If number = 2 Then CandidateName = "reverse-true"
6187             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6188             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 63
6190             If number = 1 Then CandidateName = "length-less-thickness"
6191             If number = 2 Then CandidateName = "profile-less-thickness"
6192             If number = 3 Then CandidateName = "offset-less-thickness"
6193             If number = 4 Then CandidateName = "unchanged-length"
        Case 87
6195             If number = 1 Then CandidateName = "edge-distance-align1"
6196             If number = 2 Then CandidateName = "edge-distance-align2"
6197             If number = 3 Then CandidateName = "face-distance-align1"
6198             If number = 4 Then CandidateName = "face-distance-align2"
6199             If number = 5 Then CandidateName = "face-distance-flip"
        Case 140
6201             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6202             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6203             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6204             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6205             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6206             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6207             If number = 7 Then CandidateName = "edge-start-vertex"
6208             If number = 8 Then CandidateName = "curve-start-vertex"
6209             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 141
6211             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6212             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6213             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6214             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6215             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6216             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6217             If number = 7 Then CandidateName = "edge-start-vertex"
6218             If number = 8 Then CandidateName = "curve-start-vertex"
6219             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 142
6221             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6222             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6223             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6224             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6225             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6226             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6227             If number = 7 Then CandidateName = "edge-start-vertex"
6228             If number = 8 Then CandidateName = "curve-start-vertex"
6229             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 143
6231             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6232             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6233             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6234             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6235             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6236             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6237             If number = 7 Then CandidateName = "edge-start-vertex"
6238             If number = 8 Then CandidateName = "curve-start-vertex"
6239             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 144
6241             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6242             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6243             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6244             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6245             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6246             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6247             If number = 7 Then CandidateName = "edge-start-vertex"
6248             If number = 8 Then CandidateName = "curve-start-vertex"
6249             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 145
6251             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6252             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6253             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6254             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6255             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6256             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6257             If number = 7 Then CandidateName = "edge-start-vertex"
6258             If number = 8 Then CandidateName = "curve-start-vertex"
6259             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 146
6261             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6262             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6263             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6264             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6265             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6266             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6267             If number = 7 Then CandidateName = "edge-start-vertex"
6268             If number = 8 Then CandidateName = "curve-start-vertex"
6269             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 147
6271             If number = 1 Then CandidateName = "segments-only-height-pitch"
6272             If number = 2 Then CandidateName = "first-pitch-before-insert"
6273             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Sub PlacementChecks(ByVal index As Long)
6278     placementProblems = "": placementChecked = 0: placementSkipped = 0
6279     Select Case index
        Case 98
6281             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6282             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 99
6284             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6285             CheckPlacement "block2", Array(40.0#, 0.0#, 20.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#), True, True
        Case 100
6287             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6288             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#), True, True
        Case 101
6290             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6291             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6292             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 102
6294             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6295             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6296             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 103
6298             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6299             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6300             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 104
6302             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6303             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6304             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 105
6306             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6307             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6308             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6309             CheckPlacement "mid2/ring", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6310             CheckPlacement "mid2/pair/block", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6311             CheckPlacement "mid2/pair/pin", Array(80.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 106
6313             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6314             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 107
6316             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6317             CheckPlacement "block2", Array(5.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 108
6319             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6320             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 109
6322             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6323             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 110
6325             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6326             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 111
6328             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6329             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 112
6331             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6332             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 113
6334             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6335             CheckPlacement "block2", Array(20.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 114
6337             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6338             CheckPlacement "block2", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 115
6340             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6341             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 116
6343             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6344             CheckPlacement "block", Array(0.0#, 0.0#, 35.0#), Array(0.707107#, -0.707107#, 0.0#, 0.707107#, 0.707107#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 117
6346             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6347             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 118
6349             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6350             CheckPlacement "block2", Array(15.0#, 5.0#, 10.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 119
6352             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6353             CheckPlacement "block2", Array(20.0#, -20.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 120
6355             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6356             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 121
6358             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6359             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#), True, False
        Case 122
6361             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6362             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(0.707107#, 0.0#, 0.707107#, 0.0#, 1.0#, 0.0#, -0.707107#, 0.0#, 0.707107#), True, False
        Case 134
6364             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6365             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6366             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 135
6368             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6369             placementSkipped = placementSkipped + 1
6370             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 136
6372             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6373             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6374             placementSkipped = placementSkipped + 1
        Case 137
6376             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6377             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6378             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
    End Select
6380     FinishPlacements
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
6384     Select Case index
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
        Case 74: IsAssembly = False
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
        Case 97: IsAssembly = True
        Case 98: IsAssembly = True
        Case 99: IsAssembly = True
        Case 100: IsAssembly = True
        Case 101: IsAssembly = True
        Case 102: IsAssembly = True
        Case 103: IsAssembly = True
        Case 104: IsAssembly = True
        Case 105: IsAssembly = True
        Case 106: IsAssembly = True
        Case 107: IsAssembly = True
        Case 108: IsAssembly = True
        Case 109: IsAssembly = True
        Case 110: IsAssembly = True
        Case 111: IsAssembly = True
        Case 112: IsAssembly = True
        Case 113: IsAssembly = True
        Case 114: IsAssembly = True
        Case 115: IsAssembly = True
        Case 116: IsAssembly = True
        Case 117: IsAssembly = True
        Case 118: IsAssembly = True
        Case 119: IsAssembly = True
        Case 120: IsAssembly = True
        Case 121: IsAssembly = True
        Case 122: IsAssembly = True
        Case 123: IsAssembly = True
        Case 124: IsAssembly = True
        Case 125: IsAssembly = True
        Case 126: IsAssembly = True
        Case 127: IsAssembly = True
        Case 128: IsAssembly = True
        Case 129: IsAssembly = True
        Case 130: IsAssembly = True
        Case 131: IsAssembly = True
        Case 132: IsAssembly = True
        Case 133: IsAssembly = True
        Case 134: IsAssembly = True
        Case 135: IsAssembly = True
        Case 136: IsAssembly = True
        Case 137: IsAssembly = True
        Case 138: IsAssembly = True
        Case 139: IsAssembly = True
        Case 140: IsAssembly = False
        Case 141: IsAssembly = False
        Case 142: IsAssembly = False
        Case 143: IsAssembly = False
        Case 144: IsAssembly = False
        Case 145: IsAssembly = False
        Case 146: IsAssembly = False
        Case 147: IsAssembly = False
        Case 148: IsAssembly = False
        Case 149: IsAssembly = False
    End Select
End Function

Private Function IsDrawing(ByVal index As Long) As Boolean
6539     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
6543     Select Case index
        Case 149: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
6549     Select Case index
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
        Case 75
6626             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6627             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
6629             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6630             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
6632             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6633             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
6635             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6636             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
6638             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6639             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
6641             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6642             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
6644             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6645             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6647             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6648             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6650             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6651             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6653             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6654             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6656             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6657             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 86
6659             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6660             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6662             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6663             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6665             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6666             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6668             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6669             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 90
6671             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6672             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6674             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6675             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6677             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6678             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6680             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6681             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6683             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6684             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6686             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6687             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6689             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6690             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
6692             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6693             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 98
6695             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6696             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 99
6698             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6699             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 100
6701             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6702             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 101
6704             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6705             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6706             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 102
6708             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6709             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6710             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 103
6712             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6713             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6714             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 104
6716             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6717             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6718             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 105
6720             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6721             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6722             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 106
6724             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6725             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 107
6727             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6728             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 108
6730             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6731             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 109
6733             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6734             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 110
6736             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6737             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 111
6739             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6740             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 112
6742             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6743             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 113
6745             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6746             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 114
6748             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6749             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 115
6751             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6752             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 116
6754             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6755             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 117
6757             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6758             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 118
6760             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6761             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 119
6763             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6764             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 120
6766             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6767             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 121
6769             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6770             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 122
6772             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6773             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 123
        Case 124
        Case 125
        Case 126
        Case 127
        Case 128
        Case 129
        Case 130
        Case 131
        Case 132
        Case 133
        Case 134
6786             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6787             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6788             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 135
6790             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6791             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6792             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 136
6794             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6795             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6796             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 137
6798             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6799             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6800             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 138
        Case 139
        Case 140
        Case 141
        Case 142
        Case 143
        Case 144
        Case 145
        Case 146
        Case 147
        Case 148
        Case 149
6813             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6818     Select Case index
        Case 75: DependencyIds = "P01a,P02a"
        Case 76: DependencyIds = "P01a,P02a"
        Case 77: DependencyIds = "P01a,P02a"
        Case 78: DependencyIds = "P01a,P02a"
        Case 79: DependencyIds = "P01a,P02a"
        Case 80: DependencyIds = "P01a,P02a"
        Case 81: DependencyIds = "P01a,P02a"
        Case 82: DependencyIds = "P01a,P02a"
        Case 83: DependencyIds = "P01a,P02a"
        Case 84: DependencyIds = "P01a,P02a"
        Case 85: DependencyIds = "P01a,P02a"
        Case 86: DependencyIds = "P03a,P16a"
        Case 87: DependencyIds = "P03a,P16a"
        Case 88: DependencyIds = "P01a,P16a"
        Case 89: DependencyIds = "P01a,P16a"
        Case 90: DependencyIds = "P01a,P02a"
        Case 91: DependencyIds = "P01a,P02a"
        Case 92: DependencyIds = "P01a,P02a"
        Case 93: DependencyIds = "P01a,P02a"
        Case 94: DependencyIds = "P01a,P02a"
        Case 95: DependencyIds = "P01a,P02a"
        Case 96: DependencyIds = "P01a,P02a"
        Case 97: DependencyIds = "P01a,P02a"
        Case 98: DependencyIds = "P01a,P01a"
        Case 99: DependencyIds = "P01a,P01a"
        Case 100: DependencyIds = "P01a,P01a"
        Case 101: DependencyIds = "P01a,P16a,P02a"
        Case 102: DependencyIds = "P01a,P16a,P02a"
        Case 103: DependencyIds = "P01a,P16a,P02a"
        Case 104: DependencyIds = "P01a,P16a,P02a"
        Case 105: DependencyIds = "P01a,P16a,P02a"
        Case 106: DependencyIds = "P01a,P01a"
        Case 107: DependencyIds = "P01a,P01a"
        Case 108: DependencyIds = "P01a,P01a"
        Case 109: DependencyIds = "P02a,P01a"
        Case 110: DependencyIds = "P02a,P01a"
        Case 111: DependencyIds = "P02a,P01a"
        Case 112: DependencyIds = "P01a,P01a"
        Case 113: DependencyIds = "P01a,P01a"
        Case 114: DependencyIds = "P01a,P01a"
        Case 115: DependencyIds = "P02a,P01a"
        Case 116: DependencyIds = "P02a,P01a"
        Case 117: DependencyIds = "P01a,P01a"
        Case 118: DependencyIds = "P01a,P01a"
        Case 119: DependencyIds = "P01a,P01a"
        Case 120: DependencyIds = "P01a,P16a"
        Case 121: DependencyIds = "P01a,P16a"
        Case 122: DependencyIds = "P01a,P16a"
        Case 134: DependencyIds = "P01a,P16a,P02a"
        Case 135: DependencyIds = "P01a,P16a,P02a"
        Case 136: DependencyIds = "P01a,P16a,P02a"
        Case 137: DependencyIds = "P01a,P16a,P02a"
        Case 149: DependencyIds = "D04a"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6880     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6883     doc.ClearSelection2 True
6884     StartSketch "XY", Nothing, 0.0#
6885     p = LocalPoint(0.0#, 0.0#, 0.0#)
6886     q = p
6887     p(0) = p(0) - 0.01#
6888     p(1) = p(1) - 0.015#
6889     q(0) = q(0) + 0.01#
6890     q(1) = q(1) + 0.015#
6891     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6892     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6894     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6895     EndEntity
6896     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6897     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6898     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6900     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6902     doc.SketchManager.InsertSketch True
6903     Set feature = NewestFeature()
6904     Remember "0", feature
6905     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6908     doc.ClearSelection2 True
6909     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6911     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6913     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6914     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6922     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6925     doc.ClearSelection2 True
6926     StartSketch "XY", Nothing, 0.0#
6927     p = LocalPoint(0.0#, 0.0#, 0.0#)
6928     q = p
6929     p(0) = p(0) - 0.01#
6930     p(1) = p(1) - 0.015#
6931     q(0) = q(0) + 0.01#
6932     q(1) = q(1) + 0.015#
6933     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6934     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6936     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6937     EndEntity
6938     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6939     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6940     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6942     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6944     doc.SketchManager.InsertSketch True
6945     Set feature = NewestFeature()
6946     Remember "0", feature
6947     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6950     doc.ClearSelection2 True
6951     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6953     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6955     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6956     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6965     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6968     doc.ClearSelection2 True
6969     StartSketch "XZ", Nothing, 0.0#
6970     p = LocalPoint(0.02#, 0.0#, 0.0#)
6971     q = LocalPoint(0.03#, 0.0#, 0.04#)
6972     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6973     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6975     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6976     EndEntity
6977     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6978     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6979     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6981     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6983     doc.SketchManager.InsertSketch True
6984     Set feature = NewestFeature()
6985     Remember "0", feature
6986     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6989     doc.ClearSelection2 True
6990     Set feature = Ref("last")
6991     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6993     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6995     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6997     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6999     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7000     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7009     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7012     doc.ClearSelection2 True
7013     StartSketch "XZ", Nothing, 0.0#
7014     p = LocalPoint(0.02#, 0.0#, 0.0#)
7015     q = LocalPoint(0.03#, 0.0#, 0.04#)
7016     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7017     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7019     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7020     EndEntity
7021     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7022     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7023     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7025     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7027     doc.SketchManager.InsertSketch True
7028     Set feature = NewestFeature()
7029     Remember "0", feature
7030     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7033     doc.ClearSelection2 True
7034     Set feature = Ref("last")
7035     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7037     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7039     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7041     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7043     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7044     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7053     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7056     doc.ClearSelection2 True
7057     StartSketch "XY", Nothing, 0.0#
7058     p = LocalPoint(0.0#, 0.0#, 0.0#)
7059     q = p
7060     p(0) = p(0) - 0.01#
7061     p(1) = p(1) - 0.015#
7062     q(0) = q(0) + 0.01#
7063     q(1) = q(1) + 0.015#
7064     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7065     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7067     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7068     EndEntity
7069     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7070     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7071     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7073     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7075     doc.SketchManager.InsertSketch True
7076     Set feature = NewestFeature()
7077     Remember "0", feature
7078     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7081     doc.ClearSelection2 True
7082     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7084     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7086     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7087     Remember "1", feature
7088     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7091     doc.ClearSelection2 True
7092     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
7093     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7095     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7096     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7105     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7108     doc.ClearSelection2 True
7109     StartSketch "XY", Nothing, 0.0#
7110     p = LocalPoint(0.0#, 0.0#, 0.0#)
7111     q = p
7112     p(0) = p(0) - 0.01#
7113     p(1) = p(1) - 0.015#
7114     q(0) = q(0) + 0.01#
7115     q(1) = q(1) + 0.015#
7116     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7117     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7119     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7120     EndEntity
7121     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7122     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7123     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7125     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7127     doc.SketchManager.InsertSketch True
7128     Set feature = NewestFeature()
7129     Remember "0", feature
7130     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7133     doc.ClearSelection2 True
7134     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7136     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7138     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7139     Remember "1", feature
7140     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7143     doc.ClearSelection2 True
7144     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
7145     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7147     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
7148     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7156     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7159     doc.ClearSelection2 True
7160     StartSketch "XY", Nothing, 0.0#
7161     p = LocalPoint(0.0#, 0.0#, 0.0#)
7162     q = p
7163     p(0) = p(0) - 0.01#
7164     p(1) = p(1) - 0.015#
7165     q(0) = q(0) + 0.01#
7166     q(1) = q(1) + 0.015#
7167     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7168     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7170     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7171     EndEntity
7172     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7173     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7174     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7176     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7178     doc.SketchManager.InsertSketch True
7179     Set feature = NewestFeature()
7180     Remember "0", feature
7181     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7184     doc.ClearSelection2 True
7185     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7187     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7189     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7190     Remember "1", feature
7191     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
7192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7194     doc.ClearSelection2 True
7195     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7197     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7198     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7199     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7207     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7210     doc.ClearSelection2 True
7211     StartSketch "XY", Nothing, 0.0#
7212     p = LocalPoint(0.0#, 0.0#, 0.0#)
7213     q = p
7214     p(0) = p(0) - 0.01#
7215     p(1) = p(1) - 0.015#
7216     q(0) = q(0) + 0.01#
7217     q(1) = q(1) + 0.015#
7218     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7219     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7221     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7222     EndEntity
7223     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7224     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7225     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7227     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7229     doc.SketchManager.InsertSketch True
7230     Set feature = NewestFeature()
7231     Remember "0", feature
7232     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7235     doc.ClearSelection2 True
7236     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7238     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7240     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7241     Remember "1", feature
7242     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
7243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7245     doc.ClearSelection2 True
7246     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7248     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7249     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7250     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7258     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7261     doc.ClearSelection2 True
7262     StartSketch "XY", Nothing, 0.0#
7263     p = LocalPoint(0.0#, 0.0#, 0.0#)
7264     q = p
7265     p(0) = p(0) - 0.01#
7266     p(1) = p(1) - 0.015#
7267     q(0) = q(0) + 0.01#
7268     q(1) = q(1) + 0.015#
7269     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7270     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7272     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7273     EndEntity
7274     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7275     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7276     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7278     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7280     doc.SketchManager.InsertSketch True
7281     Set feature = NewestFeature()
7282     Remember "0", feature
7283     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7286     doc.ClearSelection2 True
7287     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7289     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7291     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7292     Remember "1", feature
7293     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
7294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
7297     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
7298     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7300     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7301     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7302     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
7312     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7315     doc.ClearSelection2 True
7316     StartSketch "XY", Nothing, 0.0#
7317     p = LocalPoint(0.0#, 0.0#, 0.0#)
7318     q = p
7319     p(0) = p(0) - 0.01#
7320     p(1) = p(1) - 0.015#
7321     q(0) = q(0) + 0.01#
7322     q(1) = q(1) + 0.015#
7323     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7324     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7326     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7327     EndEntity
7328     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7329     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7330     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7332     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7334     doc.SketchManager.InsertSketch True
7335     Set feature = NewestFeature()
7336     Remember "0", feature
7337     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7340     doc.ClearSelection2 True
7341     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7343     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7345     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7346     Remember "1", feature
7347     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
7348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7350     doc.ClearSelection2 True
7351     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
7352     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
7353     If Not IsFilletCandidate(probeCandidate) Then
7354         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
7355         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7357         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
7358         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
7359         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
7361         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
7363     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
7364     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
7374     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7377     doc.ClearSelection2 True
7378     StartSketch "XY", Nothing, 0.0#
7379     p = LocalPoint(0.0#, 0.0#, 0.0#)
7380     q = p
7381     p(0) = p(0) - 0.01#
7382     p(1) = p(1) - 0.015#
7383     q(0) = q(0) + 0.01#
7384     q(1) = q(1) + 0.015#
7385     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7386     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7388     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7389     EndEntity
7390     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7391     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7392     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7394     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7396     doc.SketchManager.InsertSketch True
7397     Set feature = NewestFeature()
7398     Remember "0", feature
7399     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7402     doc.ClearSelection2 True
7403     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7405     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7407     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7408     Remember "1", feature
7409     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
7410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7412     doc.ClearSelection2 True
7413     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
7414     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
7415     If Not IsFilletCandidate(probeCandidate) Then
7416         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
7417         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7419         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
7420         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
7421         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
7423         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
7425     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
7426     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7434     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7437     doc.ClearSelection2 True
7438     StartSketch "XY", Nothing, 0.0#
7439     p = LocalPoint(0.0#, 0.0#, 0.0#)
7440     q = p
7441     p(0) = p(0) - 0.01#
7442     p(1) = p(1) - 0.015#
7443     q(0) = q(0) + 0.01#
7444     q(1) = q(1) + 0.015#
7445     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7446     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7448     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7449     EndEntity
7450     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7451     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7452     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7456     doc.SketchManager.InsertSketch True
7457     Set feature = NewestFeature()
7458     Remember "0", feature
7459     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7462     doc.ClearSelection2 True
7463     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7465     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7467     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7468     Remember "1", feature
7469     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
7470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7472     doc.ClearSelection2 True
7473     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7475     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
7476     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7477     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7485     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7488     doc.ClearSelection2 True
7489     StartSketch "XY", Nothing, 0.0#
7490     p = LocalPoint(0.0#, 0.0#, 0.0#)
7491     q = p
7492     p(0) = p(0) - 0.01#
7493     p(1) = p(1) - 0.015#
7494     q(0) = q(0) + 0.01#
7495     q(1) = q(1) + 0.015#
7496     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7497     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7499     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7500     EndEntity
7501     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7502     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7503     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7505     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7507     doc.SketchManager.InsertSketch True
7508     Set feature = NewestFeature()
7509     Remember "0", feature
7510     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7513     doc.ClearSelection2 True
7514     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7516     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7518     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7519     Remember "1", feature
7520     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
7521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7523     doc.ClearSelection2 True
7524     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7526     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
7527     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7528     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7536     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7539     doc.ClearSelection2 True
7540     StartSketch "XY", Nothing, 0.0#
7541     p = LocalPoint(0.0#, 0.0#, 0.0#)
7542     q = p
7543     p(0) = p(0) - 0.01#
7544     p(1) = p(1) - 0.015#
7545     q(0) = q(0) + 0.01#
7546     q(1) = q(1) + 0.015#
7547     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7548     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7550     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7551     EndEntity
7552     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7553     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7554     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7556     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7558     doc.SketchManager.InsertSketch True
7559     Set feature = NewestFeature()
7560     Remember "0", feature
7561     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7564     doc.ClearSelection2 True
7565     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7567     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7569     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7570     Remember "1", feature
7571     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
7572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7574     doc.ClearSelection2 True
7575     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
7576     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7578     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
7579     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7580     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7588     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7591     doc.ClearSelection2 True
7592     StartSketch "XY", Nothing, 0.0#
7593     p = LocalPoint(0.0#, 0.0#, 0.0#)
7594     q = p
7595     p(0) = p(0) - 0.01#
7596     p(1) = p(1) - 0.015#
7597     q(0) = q(0) + 0.01#
7598     q(1) = q(1) + 0.015#
7599     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7600     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7602     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7603     EndEntity
7604     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7605     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7606     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7608     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7610     doc.SketchManager.InsertSketch True
7611     Set feature = NewestFeature()
7612     Remember "0", feature
7613     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7616     doc.ClearSelection2 True
7617     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7619     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7621     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7622     Remember "1", feature
7623     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
7624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7626     doc.ClearSelection2 True
7627     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
7628     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7630     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
7631     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7632     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7640     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7641     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7643     doc.ClearSelection2 True
7644     StartSketch "XY", Nothing, 0.0#
7645     p = LocalPoint(0.0#, 0.0#, 0.0#)
7646     q = p
7647     p(0) = p(0) - 0.01#
7648     p(1) = p(1) - 0.015#
7649     q(0) = q(0) + 0.01#
7650     q(1) = q(1) + 0.015#
7651     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7652     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7654     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7655     EndEntity
7656     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7657     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7658     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7660     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7662     doc.SketchManager.InsertSketch True
7663     Set feature = NewestFeature()
7664     Remember "0", feature
7665     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7668     doc.ClearSelection2 True
7669     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7671     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7673     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7674     Remember "1", feature
7675     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7678     doc.ClearSelection2 True
7679     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
7680     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7681     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7689     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7692     doc.ClearSelection2 True
7693     StartSketch "XY", Nothing, 0.0#
7694     p = LocalPoint(0.0#, 0.0#, 0.0#)
7695     q = p
7696     p(0) = p(0) - 0.01#
7697     p(1) = p(1) - 0.015#
7698     q(0) = q(0) + 0.01#
7699     q(1) = q(1) + 0.015#
7700     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7701     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7703     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7704     EndEntity
7705     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7706     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7707     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7709     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7711     doc.SketchManager.InsertSketch True
7712     Set feature = NewestFeature()
7713     Remember "0", feature
7714     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7717     doc.ClearSelection2 True
7718     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7720     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7722     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7723     Remember "1", feature
7724     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7727     doc.ClearSelection2 True
7728     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
7729     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7730     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7738     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7741     doc.ClearSelection2 True
7742     StartSketch "XY", Nothing, 0.0#
7743     p = LocalPoint(0.0#, 0.0#, 0.0#)
7744     q = p
7745     p(0) = p(0) - 0.01#
7746     p(1) = p(1) - 0.015#
7747     q(0) = q(0) + 0.01#
7748     q(1) = q(1) + 0.015#
7749     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7750     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7752     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7753     EndEntity
7754     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7755     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7756     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7760     doc.SketchManager.InsertSketch True
7761     Set feature = NewestFeature()
7762     Remember "0", feature
7763     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
7767     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7769     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7771     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7772     Remember "1", feature
7773     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
7774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7776     doc.ClearSelection2 True
7777     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7779     doc.InsertFeatureShell 0.0015#, False
7780     Set feature = NewestFeature()
7781     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7783     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7784     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7792     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7795     doc.ClearSelection2 True
7796     StartSketch "XY", Nothing, 0.0#
7797     p = LocalPoint(0.0#, 0.0#, 0.0#)
7798     q = p
7799     p(0) = p(0) - 0.01#
7800     p(1) = p(1) - 0.015#
7801     q(0) = q(0) + 0.01#
7802     q(1) = q(1) + 0.015#
7803     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7804     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7806     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7807     EndEntity
7808     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7809     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7810     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7812     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7814     doc.SketchManager.InsertSketch True
7815     Set feature = NewestFeature()
7816     Remember "0", feature
7817     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7820     doc.ClearSelection2 True
7821     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7823     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7825     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7826     Remember "1", feature
7827     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7830     doc.ClearSelection2 True
7831     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7833     doc.InsertFeatureShell 0.002#, False
7834     Set feature = NewestFeature()
7835     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7837     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7838     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7849     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7852     doc.ClearSelection2 True
7853     StartSketch "XY", Nothing, 0.0#
7854     p = LocalPoint(0.0#, 0.0#, 0.0#)
7855     q = LocalPoint(0.06#, 0.04#, 0.0#)
7856     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7857     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7859     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7860     EndEntity
7861     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7862     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7863     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7865     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7867     doc.SketchManager.InsertSketch True
7868     Set feature = NewestFeature()
7869     Remember "0", feature
7870     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7873     doc.ClearSelection2 True
7874     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7876     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7878     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7879     Remember "1", feature
7880     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7883     doc.ClearSelection2 True
7884     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7885     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7887     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7888     Remember "hole", feature
7889     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7892     doc.ClearSelection2 True
7893     Set axis1 = WorldAxis(1, 0, 0)
7894     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7896     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7898     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7900     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7901     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7903     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7905     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7906     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7917     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7920     doc.ClearSelection2 True
7921     StartSketch "XY", Nothing, 0.0#
7922     p = LocalPoint(0.0#, 0.0#, 0.0#)
7923     q = LocalPoint(0.06#, 0.04#, 0.0#)
7924     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7925     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7927     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7928     EndEntity
7929     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7930     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7931     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7933     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7935     doc.SketchManager.InsertSketch True
7936     Set feature = NewestFeature()
7937     Remember "0", feature
7938     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7941     doc.ClearSelection2 True
7942     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7944     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7946     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7947     Remember "1", feature
7948     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7951     doc.ClearSelection2 True
7952     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7953     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7955     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7956     Remember "hole", feature
7957     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7960     doc.ClearSelection2 True
7961     Set axis1 = WorldAxis(1, 0, 0)
7962     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7964     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7966     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7968     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7969     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7971     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7973     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7974     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7983     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7986     doc.ClearSelection2 True
7987     StartSketch "XY", Nothing, 0.0#
7988     p = LocalPoint(0.0#, 0.0#, 0.0#)
7989     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
7990     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7992     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7993     EndEntity
7994     Require segment, "Sketch entity creation failed"
7995     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7997     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7999     doc.SketchManager.InsertSketch True
8000     Set feature = NewestFeature()
8001     Remember "0", feature
8002     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8005     doc.ClearSelection2 True
8006     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8008     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8010     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8011     Remember "1", feature
8012     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8015     doc.ClearSelection2 True
8016     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8017     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8019     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8020     Remember "hole", feature
8021     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8024     doc.ClearSelection2 True
8025     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8027     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8029     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8030     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8032     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8034     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
8035     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8044     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8047     doc.ClearSelection2 True
8048     StartSketch "XY", Nothing, 0.0#
8049     p = LocalPoint(0.0#, 0.0#, 0.0#)
8050     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8051     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8053     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8054     EndEntity
8055     Require segment, "Sketch entity creation failed"
8056     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8058     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8060     doc.SketchManager.InsertSketch True
8061     Set feature = NewestFeature()
8062     Remember "0", feature
8063     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8066     doc.ClearSelection2 True
8067     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8069     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8071     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8072     Remember "1", feature
8073     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8076     doc.ClearSelection2 True
8077     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8078     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8080     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8081     Remember "hole", feature
8082     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8085     doc.ClearSelection2 True
8086     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8088     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8090     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8091     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8093     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8095     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
8096     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8104     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8107     doc.ClearSelection2 True
8108     StartSketch "XY", Nothing, 0.0#
8109     p = LocalPoint(0.0#, 0.0#, 0.0#)
8110     q = p
8111     p(0) = p(0) - 0.01#
8112     p(1) = p(1) - 0.015#
8113     q(0) = q(0) + 0.01#
8114     q(1) = q(1) + 0.015#
8115     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8116     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8118     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8119     EndEntity
8120     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8121     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8122     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8124     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8126     doc.SketchManager.InsertSketch True
8127     Set feature = NewestFeature()
8128     Remember "0", feature
8129     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8132     doc.ClearSelection2 True
8133     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8135     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8137     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8138     Remember "1", feature
8139     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
8140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8142     doc.ClearSelection2 True
8143     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
8144     p = LocalPoint(0.0#, 0.015#, 0.005#)
8145     q = p
8146     p(0) = p(0) - 0.0025#
8147     p(1) = p(1) - 0.0025#
8148     q(0) = q(0) + 0.0025#
8149     q(1) = q(1) + 0.0025#
8150     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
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
8163     Remember "boss_profile", feature
8164     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
8165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8167     doc.ClearSelection2 True
8168     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8170     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8172     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
8173     Remember "boss", feature
8174     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
8175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8177     doc.ClearSelection2 True
8178     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
8180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8182     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8183     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8185     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8187     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8188     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8196     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8199     doc.ClearSelection2 True
8200     StartSketch "XY", Nothing, 0.0#
8201     p = LocalPoint(0.0#, 0.0#, 0.0#)
8202     q = p
8203     p(0) = p(0) - 0.01#
8204     p(1) = p(1) - 0.015#
8205     q(0) = q(0) + 0.01#
8206     q(1) = q(1) + 0.015#
8207     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8208     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8210     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8211     EndEntity
8212     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8213     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8214     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8216     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8218     doc.SketchManager.InsertSketch True
8219     Set feature = NewestFeature()
8220     Remember "0", feature
8221     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8224     doc.ClearSelection2 True
8225     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8227     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8229     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8230     Remember "1", feature
8231     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
8232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8234     doc.ClearSelection2 True
8235     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
8236     p = LocalPoint(0.0#, 0.015#, 0.005#)
8237     q = p
8238     p(0) = p(0) - 0.003#
8239     p(1) = p(1) - 0.0025#
8240     q(0) = q(0) + 0.003#
8241     q(1) = q(1) + 0.0025#
8242     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8243     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8245     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8246     EndEntity
8247     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8248     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8249     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8253     doc.SketchManager.InsertSketch True
8254     Set feature = NewestFeature()
8255     Remember "boss_profile", feature
8256     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
8257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8259     doc.ClearSelection2 True
8260     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8262     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8264     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
8265     Remember "boss", feature
8266     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
8267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8269     doc.ClearSelection2 True
8270     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
8272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8274     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8275     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8277     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8279     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8280     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
8289     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
8290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8292     doc.ClearSelection2 True
8293     StartSketch "XY", Nothing, 0.0#
8294     p = LocalPoint(0.0#, 0.0#, 0.0#)
8295     q = LocalPoint(0.03#, 0.0#, 0.0#)
8296     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8297     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8299     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8300     EndEntity
8301     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8303     segment.ConstructionGeometry = False
8304     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8305     p = LocalPoint(0.03#, 0.0#, 0.0#)
8306     q = LocalPoint(0.04#, 0.01#, 0.0#)
8307     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
8308     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
8309     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
8311     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
8312     EndEntity
8313     Require segment, "Sketch entity creation failed"
8314     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
8315     p = LocalPoint(0.04#, 0.01#, 0.0#)
8316     q = LocalPoint(0.04#, 0.03#, 0.0#)
8317     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8318     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8320     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8321     EndEntity
8322     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8324     segment.ConstructionGeometry = False
8325     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8329     doc.SketchManager.InsertSketch True
8330     Set feature = NewestFeature()
8331     Remember "path", feature
8332     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
8336     StartSketch "YZ", Nothing, 0.0#
8337     p = LocalPoint(0.0#, 0.0#, 0.0#)
8338     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.002#))
8339     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8341     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
8342     EndEntity
8343     Require segment, "Sketch entity creation failed"
8344     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8348     doc.SketchManager.InsertSketch True
8349     Set feature = NewestFeature()
8350     Remember "profile", feature
8351     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8354     doc.ClearSelection2 True
8355     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8357     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8358     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8360     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8362     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8363     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
8372     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
8373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8375     doc.ClearSelection2 True
8376     StartSketch "XY", Nothing, 0.0#
8377     p = LocalPoint(0.0#, 0.0#, 0.0#)
8378     q = LocalPoint(0.03#, 0.0#, 0.0#)
8379     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8380     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8382     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8383     EndEntity
8384     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8386     segment.ConstructionGeometry = False
8387     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8388     p = LocalPoint(0.03#, 0.0#, 0.0#)
8389     q = LocalPoint(0.04#, 0.01#, 0.0#)
8390     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
8391     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
8392     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
8394     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
8395     EndEntity
8396     Require segment, "Sketch entity creation failed"
8397     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
8398     p = LocalPoint(0.04#, 0.01#, 0.0#)
8399     q = LocalPoint(0.04#, 0.03#, 0.0#)
8400     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8401     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8403     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8404     EndEntity
8405     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8407     segment.ConstructionGeometry = False
8408     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8410     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8412     doc.SketchManager.InsertSketch True
8413     Set feature = NewestFeature()
8414     Remember "path", feature
8415     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8418     doc.ClearSelection2 True
8419     StartSketch "YZ", Nothing, 0.0#
8420     p = LocalPoint(0.0#, 0.0#, 0.0#)
8421     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
8422     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8424     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8425     EndEntity
8426     Require segment, "Sketch entity creation failed"
8427     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8431     doc.SketchManager.InsertSketch True
8432     Set feature = NewestFeature()
8433     Remember "profile", feature
8434     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8437     doc.ClearSelection2 True
8438     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8440     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8441     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8443     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8445     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8446     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8455     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
8456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8458     doc.ClearSelection2 True
8459     StartSketch "XY", Nothing, 0.0#
8460     p = LocalPoint(0.0#, 0.0#, 0.0#)
8461     q = p
8462     p(0) = p(0) - 0.01#
8463     p(1) = p(1) - 0.01#
8464     q(0) = q(0) + 0.01#
8465     q(1) = q(1) + 0.01#
8466     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8467     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8469     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8470     EndEntity
8471     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8472     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8473     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8475     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8477     doc.SketchManager.InsertSketch True
8478     Set feature = NewestFeature()
8479     Remember "bottom", feature
8480     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
8481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8483     doc.ClearSelection2 True
8484     StartSketch "XY", Nothing, 0.03#
8485     p = LocalPoint(0.0#, 0.0#, 0.03#)
8486     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8487     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8489     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8490     EndEntity
8491     Require segment, "Sketch entity creation failed"
8492     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8496     doc.SketchManager.InsertSketch True
8497     Set feature = NewestFeature()
8498     Remember "top", feature
8499     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
8500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8502     doc.ClearSelection2 True
8503     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8505     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
8506     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8508     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
8510     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
8511     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8520     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
8521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8523     doc.ClearSelection2 True
8524     StartSketch "XY", Nothing, 0.0#
8525     p = LocalPoint(0.0#, 0.0#, 0.0#)
8526     q = p
8527     p(0) = p(0) - 0.01#
8528     p(1) = p(1) - 0.01#
8529     q(0) = q(0) + 0.01#
8530     q(1) = q(1) + 0.01#
8531     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8532     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8534     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8535     EndEntity
8536     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8537     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8538     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8540     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8542     doc.SketchManager.InsertSketch True
8543     Set feature = NewestFeature()
8544     Remember "bottom", feature
8545     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
8546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8548     doc.ClearSelection2 True
8549     StartSketch "XY", Nothing, 0.04#
8550     p = LocalPoint(0.0#, 0.0#, 0.04#)
8551     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8552     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8554     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8555     EndEntity
8556     Require segment, "Sketch entity creation failed"
8557     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8559     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8561     doc.SketchManager.InsertSketch True
8562     Set feature = NewestFeature()
8563     Remember "top", feature
8564     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
8565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8567     doc.ClearSelection2 True
8568     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8570     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
8571     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8573     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
8575     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
8576     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
8585     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
8586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8588     doc.ClearSelection2 True
8589     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
8591     Set feature = doc.FirstFeature()
8592     Remember "0", feature
8593     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
8594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8596     doc.ClearSelection2 True
8597     StartSketch "XY", Nothing, 0.0#
8598     p = LocalPoint(0.0#, 0.0#, 0.0#)
8599     q = p
8600     p(0) = p(0) - 0.01#
8601     p(1) = p(1) - 0.015#
8602     q(0) = q(0) + 0.01#
8603     q(1) = q(1) + 0.015#
8604     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8605     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8607     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8608     EndEntity
8609     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8610     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8611     Set widthDimension = lastDimension
8612     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8614     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8616     doc.SketchManager.InsertSketch True
8617     Set feature = NewestFeature()
8618     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
8619     Set widthDimension = Nothing
8620     Remember "1", feature
8621     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8624     doc.ClearSelection2 True
8625     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8627     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8629     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8630     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
8632     Set display = feature.GetFirstDisplayDimension()
8633     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
8635     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
8636     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
8645     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
8646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8648     doc.ClearSelection2 True
8649     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
8651     Set feature = doc.FirstFeature()
8652     Remember "0", feature
8653     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
8654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8656     doc.ClearSelection2 True
8657     StartSketch "XY", Nothing, 0.0#
8658     p = LocalPoint(0.0#, 0.0#, 0.0#)
8659     q = p
8660     p(0) = p(0) - 0.0125#
8661     p(1) = p(1) - 0.015#
8662     q(0) = q(0) + 0.0125#
8663     q(1) = q(1) + 0.015#
8664     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8665     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8667     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8668     EndEntity
8669     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8670     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8671     Set widthDimension = lastDimension
8672     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8676     doc.SketchManager.InsertSketch True
8677     Set feature = NewestFeature()
8678     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
8679     Set widthDimension = Nothing
8680     Remember "1", feature
8681     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8684     doc.ClearSelection2 True
8685     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8687     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8689     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8690     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
8692     Set display = feature.GetFirstDisplayDimension()
8693     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
8695     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
8696     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8703     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
8704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8706     doc.ClearSelection2 True
8707     StartSketch "XY", Nothing, 0.015#
8708     p = LocalPoint(0.0#, 0.0#, 0.015#)
8709     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8710     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8712     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8713     EndEntity
8714     Require segment, "Sketch entity creation failed"
8715     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8717     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8719     doc.SketchManager.InsertSketch True
8720     Set feature = NewestFeature()
8721     Remember "0", feature
8722     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8725     doc.ClearSelection2 True
8726     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8728     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8730     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8731     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8738     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
8739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8741     doc.ClearSelection2 True
8742     StartSketch "XY", Nothing, 0.02#
8743     p = LocalPoint(0.0#, 0.0#, 0.02#)
8744     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8745     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8747     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8748     EndEntity
8749     Require segment, "Sketch entity creation failed"
8750     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8754     doc.SketchManager.InsertSketch True
8755     Set feature = NewestFeature()
8756     Remember "0", feature
8757     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8760     doc.ClearSelection2 True
8761     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8763     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8765     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8766     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8774     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8777     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8779     doc.SketchManager.Insert3DSketch True
8780     p = Array(0.0#, 0.0#, 0.0#)
8781     q = Array(0.02#, 0.0#, 0.0#)
8782     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8783     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8785     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8786     EndEntity
8787     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8789     segment.ConstructionGeometry = False
8790     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8791     p = Array(0.02#, 0.0#, 0.0#)
8792     q = Array(0.02#, 0.02#, 0.01#)
8793     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8794     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8796     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8797     EndEntity
8798     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8800     segment.ConstructionGeometry = False
8801     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8805     doc.SketchManager.Insert3DSketch True
8806     Set feature = NewestFeature()
8807     Remember "path", feature
8808     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8811     doc.ClearSelection2 True
8812     StartSketch "YZ", Nothing, 0.0#
8813     p = LocalPoint(0.0#, 0.0#, 0.0#)
8814     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8815     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8817     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8818     EndEntity
8819     Require segment, "Sketch entity creation failed"
8820     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8824     doc.SketchManager.InsertSketch True
8825     Set feature = NewestFeature()
8826     Remember "profile", feature
8827     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8830     doc.ClearSelection2 True
8831     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8833     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8834     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8836     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8838     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8839     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8847     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8850     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8852     doc.SketchManager.Insert3DSketch True
8853     p = Array(0.0#, 0.0#, 0.0#)
8854     q = Array(0.02#, 0.0#, 0.0#)
8855     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8856     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8858     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8859     EndEntity
8860     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8862     segment.ConstructionGeometry = False
8863     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8864     p = Array(0.02#, 0.0#, 0.0#)
8865     q = Array(0.02#, 0.02#, 0.015#)
8866     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8867     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8869     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8870     EndEntity
8871     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8873     segment.ConstructionGeometry = False
8874     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8876     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8878     doc.SketchManager.Insert3DSketch True
8879     Set feature = NewestFeature()
8880     Remember "path", feature
8881     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8884     doc.ClearSelection2 True
8885     StartSketch "YZ", Nothing, 0.0#
8886     p = LocalPoint(0.0#, 0.0#, 0.0#)
8887     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8888     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8890     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8891     EndEntity
8892     Require segment, "Sketch entity creation failed"
8893     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8895     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8897     doc.SketchManager.InsertSketch True
8898     Set feature = NewestFeature()
8899     Remember "profile", feature
8900     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8903     doc.ClearSelection2 True
8904     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8906     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8907     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8909     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8911     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8912     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8921     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8924     doc.ClearSelection2 True
8925     StartSketch "XY", Nothing, 0.0#
8926     p = LocalPoint(0.0#, 0.0#, 0.0#)
8927     q = p
8928     p(0) = p(0) - 0.01#
8929     p(1) = p(1) - 0.015#
8930     q(0) = q(0) + 0.01#
8931     q(1) = q(1) + 0.015#
8932     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8933     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8935     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8936     EndEntity
8937     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8938     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8939     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8941     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8943     doc.SketchManager.InsertSketch True
8944     Set feature = NewestFeature()
8945     Remember "0", feature
8946     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8949     doc.ClearSelection2 True
8950     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8952     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8954     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8955     Remember "1", feature
8956     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8959     doc.ClearSelection2 True
8960     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8962     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8964     doc.GraphicsRedraw2
8965     Set feature = lastFeature
8966     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8975     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8978     doc.ClearSelection2 True
8979     StartSketch "XY", Nothing, 0.0#
8980     p = LocalPoint(0.0#, 0.0#, 0.0#)
8981     q = p
8982     p(0) = p(0) - 0.01#
8983     p(1) = p(1) - 0.015#
8984     q(0) = q(0) + 0.01#
8985     q(1) = q(1) + 0.015#
8986     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8987     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8989     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8990     EndEntity
8991     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8992     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8993     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8995     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8997     doc.SketchManager.InsertSketch True
8998     Set feature = NewestFeature()
8999     Remember "0", feature
9000     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9003     doc.ClearSelection2 True
9004     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9006     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9008     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9009     Remember "1", feature
9010     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
9011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9013     doc.ClearSelection2 True
9014     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9016     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9018     doc.GraphicsRedraw2
9019     Set feature = lastFeature
9020     Remember "2", feature
9021     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
9022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9024     doc.ClearSelection2 True
9025     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9027     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9029     doc.GraphicsRedraw2
9030     Set feature = lastFeature
9031     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9038     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9039     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9041     doc.ClearSelection2 True
9042     StartSketch "XY", Nothing, 0.0#
9043     p = LocalPoint(0.0#, 0.0#, 0.0#)
9044     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
9045     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9047     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
9048     EndEntity
9049     Require segment, "Sketch entity creation failed"
9050     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9054     doc.SketchManager.InsertSketch True
9055     Set feature = NewestFeature()
9056     Remember "0", feature
9057     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9060     doc.ClearSelection2 True
9061     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9063     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9065     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9066     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9074     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9077     doc.ClearSelection2 True
9078     StartSketch "XY", Nothing, 0.0#
9079     p = LocalPoint(0.0#, 0.0#, 0.0#)
9080     q = LocalPoint(0.1#, 0.06#, 0.0#)
9081     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9082     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9084     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9085     EndEntity
9086     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9087     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9088     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9090     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9092     doc.SketchManager.InsertSketch True
9093     Set feature = NewestFeature()
9094     Remember "0", feature
9095     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9098     doc.ClearSelection2 True
9099     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9100     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9108     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9111     doc.ClearSelection2 True
9112     StartSketch "XY", Nothing, 0.0#
9113     p = LocalPoint(0.0#, 0.0#, 0.0#)
9114     q = LocalPoint(0.1#, 0.06#, 0.0#)
9115     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9116     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9118     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9119     EndEntity
9120     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9121     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9122     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9124     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9126     doc.SketchManager.InsertSketch True
9127     Set feature = NewestFeature()
9128     Remember "0", feature
9129     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9132     doc.ClearSelection2 True
9133     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
9134     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9143     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9146     doc.ClearSelection2 True
9147     StartSketch "XY", Nothing, 0.0#
9148     p = LocalPoint(0.0#, 0.0#, 0.0#)
9149     q = LocalPoint(0.1#, 0.06#, 0.0#)
9150     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9151     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9153     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9154     EndEntity
9155     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9156     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9157     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9161     doc.SketchManager.InsertSketch True
9162     Set feature = NewestFeature()
9163     Remember "0", feature
9164     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9167     doc.ClearSelection2 True
9168     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9169     Remember "1", feature
9170     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9173     doc.ClearSelection2 True
9174     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9175     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9176     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9185     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9188     doc.ClearSelection2 True
9189     StartSketch "XY", Nothing, 0.0#
9190     p = LocalPoint(0.0#, 0.0#, 0.0#)
9191     q = LocalPoint(0.1#, 0.06#, 0.0#)
9192     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9193     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9195     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9196     EndEntity
9197     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9198     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9199     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9201     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9203     doc.SketchManager.InsertSketch True
9204     Set feature = NewestFeature()
9205     Remember "0", feature
9206     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9209     doc.ClearSelection2 True
9210     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9211     Remember "1", feature
9212     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9215     doc.ClearSelection2 True
9216     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9217     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9218     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9227     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9230     doc.ClearSelection2 True
9231     StartSketch "XY", Nothing, 0.0#
9232     p = LocalPoint(0.0#, 0.0#, 0.0#)
9233     q = LocalPoint(0.1#, 0.06#, 0.0#)
9234     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9235     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9237     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9238     EndEntity
9239     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9240     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9241     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9243     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9245     doc.SketchManager.InsertSketch True
9246     Set feature = NewestFeature()
9247     Remember "0", feature
9248     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9251     doc.ClearSelection2 True
9252     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9253     Remember "1", feature
9254     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9257     doc.ClearSelection2 True
9258     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9259     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9260     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9269     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9272     doc.ClearSelection2 True
9273     StartSketch "XY", Nothing, 0.0#
9274     p = LocalPoint(0.0#, 0.0#, 0.0#)
9275     q = LocalPoint(0.1#, 0.06#, 0.0#)
9276     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9277     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9279     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9280     EndEntity
9281     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9282     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9283     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9285     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9287     doc.SketchManager.InsertSketch True
9288     Set feature = NewestFeature()
9289     Remember "0", feature
9290     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9293     doc.ClearSelection2 True
9294     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9295     Remember "1", feature
9296     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9299     doc.ClearSelection2 True
9300     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9301     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9302     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9311     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9314     doc.ClearSelection2 True
9315     StartSketch "XY", Nothing, 0.0#
9316     p = LocalPoint(0.0#, 0.0#, 0.0#)
9317     q = LocalPoint(0.1#, 0.06#, 0.0#)
9318     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9319     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9321     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9322     EndEntity
9323     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9324     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9325     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9329     doc.SketchManager.InsertSketch True
9330     Set feature = NewestFeature()
9331     Remember "0", feature
9332     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9335     doc.ClearSelection2 True
9336     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9337     Remember "1", feature
9338     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9341     doc.ClearSelection2 True
9342     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9343     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9344     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
9354     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9357     doc.ClearSelection2 True
9358     StartSketch "XY", Nothing, 0.0#
9359     p = LocalPoint(0.0#, 0.0#, 0.0#)
9360     q = LocalPoint(0.1#, 0.06#, 0.0#)
9361     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9362     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9364     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9365     EndEntity
9366     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9367     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9368     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9372     doc.SketchManager.InsertSketch True
9373     Set feature = NewestFeature()
9374     Remember "0", feature
9375     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9378     doc.ClearSelection2 True
9379     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9380     Remember "1", feature
9381     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9384     doc.ClearSelection2 True
9385     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9386     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
9387     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9388     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
9398     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9401     doc.ClearSelection2 True
9402     StartSketch "XY", Nothing, 0.0#
9403     p = LocalPoint(0.0#, 0.0#, 0.0#)
9404     q = LocalPoint(0.1#, 0.06#, 0.0#)
9405     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9406     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9408     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9409     EndEntity
9410     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9411     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9412     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9414     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9416     doc.SketchManager.InsertSketch True
9417     Set feature = NewestFeature()
9418     Remember "0", feature
9419     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9422     doc.ClearSelection2 True
9423     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9424     Remember "1", feature
9425     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9428     doc.ClearSelection2 True
9429     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9430     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
9431     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9432     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9441     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9444     doc.ClearSelection2 True
9445     StartSketch "XY", Nothing, 0.0#
9446     p = LocalPoint(0.0#, 0.0#, 0.0#)
9447     q = LocalPoint(0.1#, 0.06#, 0.0#)
9448     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9449     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9451     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9452     EndEntity
9453     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9454     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9455     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9457     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9459     doc.SketchManager.InsertSketch True
9460     Set feature = NewestFeature()
9461     Remember "0", feature
9462     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9465     doc.ClearSelection2 True
9466     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9467     Remember "1", feature
9468     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9471     doc.ClearSelection2 True
9472     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9473     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#, 0)
9474     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9487     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9490     doc.ClearSelection2 True
9491     StartSketch "XY", Nothing, 0.0#
9492     p = LocalPoint(0.0#, 0.0#, 0.0#)
9493     q = LocalPoint(0.1#, 0.06#, 0.0#)
9494     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9495     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9497     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9498     EndEntity
9499     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9500     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9501     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9503     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9505     doc.SketchManager.InsertSketch True
9506     Set feature = NewestFeature()
9507     Remember "0", feature
9508     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9511     doc.ClearSelection2 True
9512     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9513     Remember "1", feature
9514     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 2, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""k_factor"": 0.3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9517     doc.ClearSelection2 True
9518     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9519     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)
9520     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9529     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9532     doc.ClearSelection2 True
9533     StartSketch "XY", Nothing, 0.0#
9534     p = LocalPoint(0.0#, 0.0#, 0.0#)
9535     q = LocalPoint(0.1#, 0.06#, 0.0#)
9536     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9537     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9539     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9540     EndEntity
9541     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9542     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9543     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9545     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9547     doc.SketchManager.InsertSketch True
9548     Set feature = NewestFeature()
9549     Remember "0", feature
9550     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9553     doc.ClearSelection2 True
9554     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9555     Remember "1", feature
9556     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9559     doc.ClearSelection2 True
9560     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9561     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9562     Set flangeEdges(0) = segment
9563     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9564     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9565     Set flangeEdges(1) = segment
9566     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9567     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9568     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9569     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9578     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9581     doc.ClearSelection2 True
9582     StartSketch "XY", Nothing, 0.0#
9583     p = LocalPoint(0.0#, 0.0#, 0.0#)
9584     q = LocalPoint(0.1#, 0.06#, 0.0#)
9585     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9586     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9588     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9589     EndEntity
9590     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9591     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9592     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9594     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9596     doc.SketchManager.InsertSketch True
9597     Set feature = NewestFeature()
9598     Remember "0", feature
9599     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9602     doc.ClearSelection2 True
9603     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9604     Remember "1", feature
9605     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9608     doc.ClearSelection2 True
9609     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9610     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9611     Set flangeEdges(0) = segment
9612     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9613     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9614     Set flangeEdges(1) = segment
9615     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9616     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9617     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
9618     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9627     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9630     doc.ClearSelection2 True
9631     StartSketch "XY", Nothing, 0.0#
9632     p = LocalPoint(0.0#, 0.0#, 0.0#)
9633     q = LocalPoint(0.1#, 0.06#, 0.0#)
9634     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9635     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9637     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9638     EndEntity
9639     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9640     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9641     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9643     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9645     doc.SketchManager.InsertSketch True
9646     Set feature = NewestFeature()
9647     Remember "0", feature
9648     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9651     doc.ClearSelection2 True
9652     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9653     Remember "1", feature
9654     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9657     doc.ClearSelection2 True
9658     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9659     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9660     Set flangeEdges(0) = segment
9661     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9662     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9663     Set flangeEdges(1) = segment
9664     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9665     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9666     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
9667     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9676     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9679     doc.ClearSelection2 True
9680     StartSketch "XY", Nothing, 0.0#
9681     p = LocalPoint(0.0#, 0.0#, 0.0#)
9682     q = LocalPoint(0.1#, 0.06#, 0.0#)
9683     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9684     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9686     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9687     EndEntity
9688     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9689     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9690     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9692     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9694     doc.SketchManager.InsertSketch True
9695     Set feature = NewestFeature()
9696     Remember "0", feature
9697     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9700     doc.ClearSelection2 True
9701     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9702     Remember "1", feature
9703     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9706     doc.ClearSelection2 True
9707     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9708     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9709     Set flangeEdges(0) = segment
9710     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9711     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9712     Set flangeEdges(1) = segment
9713     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9714     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9715     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
9716     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9725     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9728     doc.ClearSelection2 True
9729     StartSketch "XY", Nothing, 0.0#
9730     p = LocalPoint(0.0#, 0.0#, 0.0#)
9731     q = LocalPoint(0.1#, 0.06#, 0.0#)
9732     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9733     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9735     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9736     EndEntity
9737     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9738     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9739     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9741     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9743     doc.SketchManager.InsertSketch True
9744     Set feature = NewestFeature()
9745     Remember "0", feature
9746     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9749     doc.ClearSelection2 True
9750     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9751     Remember "1", feature
9752     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9755     doc.ClearSelection2 True
9756     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9757     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9758     Set flangeEdges(0) = segment
9759     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9760     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9761     Set flangeEdges(1) = segment
9762     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9763     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#, 0)
9764     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
9765     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9774     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9777     doc.ClearSelection2 True
9778     StartSketch "XY", Nothing, 0.0#
9779     p = LocalPoint(0.0#, 0.0#, 0.0#)
9780     q = LocalPoint(0.1#, 0.06#, 0.0#)
9781     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9782     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9784     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9785     EndEntity
9786     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9787     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9788     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9790     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9792     doc.SketchManager.InsertSketch True
9793     Set feature = NewestFeature()
9794     Remember "0", feature
9795     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9798     doc.ClearSelection2 True
9799     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9800     Remember "1", feature
9801     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9804     doc.ClearSelection2 True
9805     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9806     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9807     Set flangeEdges(0) = segment
9808     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9809     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9810     Set flangeEdges(1) = segment
9811     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9812     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#, 0)
9813     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9814     Remember "2", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9823     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9826     doc.ClearSelection2 True
9827     StartSketch "XY", Nothing, 0.0#
9828     p = LocalPoint(0.0#, 0.0#, 0.0#)
9829     q = LocalPoint(0.1#, 0.06#, 0.0#)
9830     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9831     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9833     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9834     EndEntity
9835     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9836     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9837     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9839     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9841     doc.SketchManager.InsertSketch True
9842     Set feature = NewestFeature()
9843     Remember "0", feature
9844     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9847     doc.ClearSelection2 True
9848     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9849     Remember "1", feature
9850     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9853     doc.ClearSelection2 True
9854     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9855     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9856     Remember "2", feature
9857     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9860     doc.ClearSelection2 True
9861     p = Array(0.05#, 0.06#, 0.022#)
9862     p(2) = FlangeTop(p(2), 2, 1)
9863     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9864     Remember "3", feature
End Sub

Private Sub Build57()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9873     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9876     doc.ClearSelection2 True
9877     StartSketch "XY", Nothing, 0.0#
9878     p = LocalPoint(0.0#, 0.0#, 0.0#)
9879     q = LocalPoint(0.1#, 0.06#, 0.0#)
9880     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9881     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9883     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9884     EndEntity
9885     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9886     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9887     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9889     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9891     doc.SketchManager.InsertSketch True
9892     Set feature = NewestFeature()
9893     Remember "0", feature
9894     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9897     doc.ClearSelection2 True
9898     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9899     Remember "1", feature
9900     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9903     doc.ClearSelection2 True
9904     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9905     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9906     Remember "2", feature
9907     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9910     doc.ClearSelection2 True
9911     p = Array(0.05#, 0.06#, 0.022#)
9912     p(2) = FlangeTop(p(2), 2, 1)
9913     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9914     Remember "3", feature
End Sub

Private Sub Build58()

End Sub

Private Sub Build59()

End Sub

Private Sub Build60()

End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9935     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9938     doc.ClearSelection2 True
9939     StartSketch "XY", Nothing, 0.0#
9940     p = LocalPoint(0.0#, 0.0#, 0.0#)
9941     q = LocalPoint(0.1#, 0.06#, 0.0#)
9942     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9943     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9945     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9946     EndEntity
9947     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9948     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9949     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9951     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9953     doc.SketchManager.InsertSketch True
9954     Set feature = NewestFeature()
9955     Remember "0", feature
9956     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9959     doc.ClearSelection2 True
9960     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9961     Remember "1", feature
9962     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9965     doc.ClearSelection2 True
9966     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9967     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9968     Remember "2", feature
9969     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9972     doc.ClearSelection2 True
9973     p = Array(0.05#, 0.06#, 0.022#)
9974     p(2) = FlangeTop(p(2), 2, 1)
9975     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9976     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9985     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9988     doc.ClearSelection2 True
9989     StartSketch "XY", Nothing, 0.0#
9990     p = LocalPoint(0.0#, 0.0#, 0.0#)
9991     q = LocalPoint(0.1#, 0.06#, 0.0#)
9992     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9993     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9995     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9996     EndEntity
9997     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9998     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9999     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10001     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10003     doc.SketchManager.InsertSketch True
10004     Set feature = NewestFeature()
10005     Remember "0", feature
10006     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10009     doc.ClearSelection2 True
10010     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10011     Remember "1", feature
10012     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10017     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10018     Remember "2", feature
10019     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10022     doc.ClearSelection2 True
10023     p = Array(0.05#, 0.06#, 0.022#)
10024     p(2) = FlangeTop(p(2), 2, 1)
10025     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
10026     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10035     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10038     doc.ClearSelection2 True
10039     StartSketch "XY", Nothing, 0.0#
10040     p = LocalPoint(0.0#, 0.0#, 0.0#)
10041     q = LocalPoint(0.1#, 0.06#, 0.0#)
10042     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10043     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10045     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10046     EndEntity
10047     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10048     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10049     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10051     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10053     doc.SketchManager.InsertSketch True
10054     Set feature = NewestFeature()
10055     Remember "0", feature
10056     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10059     doc.ClearSelection2 True
10060     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10061     Remember "1", feature
10062     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10065     doc.ClearSelection2 True
10066     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10067     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10068     Set flangeEdges(0) = segment
10069     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10070     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10071     Set flangeEdges(1) = segment
10072     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10073     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10074     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
10075     Remember "2", feature
10076     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10079     doc.ClearSelection2 True
10080     Set feature = FoldedFlatPattern()
10081     Remember "3", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10090     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10093     doc.ClearSelection2 True
10094     StartSketch "XY", Nothing, 0.0#
10095     p = LocalPoint(0.0#, 0.0#, 0.0#)
10096     q = LocalPoint(0.1#, 0.06#, 0.0#)
10097     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10098     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10100     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10101     EndEntity
10102     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10103     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10104     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10106     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10108     doc.SketchManager.InsertSketch True
10109     Set feature = NewestFeature()
10110     Remember "0", feature
10111     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10114     doc.ClearSelection2 True
10115     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10116     Remember "1", feature
10117     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10120     doc.ClearSelection2 True
10121     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10122     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#, 0)
10123     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10132     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10135     doc.ClearSelection2 True
10136     StartSketch "XY", Nothing, 0.0#
10137     p = LocalPoint(0.0#, 0.0#, 0.0#)
10138     q = LocalPoint(0.1#, 0.06#, 0.0#)
10139     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10140     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10142     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10143     EndEntity
10144     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10145     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10146     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10148     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10150     doc.SketchManager.InsertSketch True
10151     Set feature = NewestFeature()
10152     Remember "0", feature
10153     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10156     doc.ClearSelection2 True
10157     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10158     Remember "1", feature
10159     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10162     doc.ClearSelection2 True
10163     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10164     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
10165     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10174     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10177     doc.ClearSelection2 True
10178     StartSketch "XY", Nothing, 0.0#
10179     p = LocalPoint(0.0#, 0.0#, 0.0#)
10180     q = LocalPoint(0.1#, 0.06#, 0.0#)
10181     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10182     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10184     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10185     EndEntity
10186     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10187     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10188     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10190     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10192     doc.SketchManager.InsertSketch True
10193     Set feature = NewestFeature()
10194     Remember "0", feature
10195     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10198     doc.ClearSelection2 True
10199     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10200     Remember "1", feature
10201     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10204     doc.ClearSelection2 True
10205     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10206     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
10207     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10216     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10219     doc.ClearSelection2 True
10220     StartSketch "XY", Nothing, 0.0#
10221     p = LocalPoint(0.0#, 0.0#, 0.0#)
10222     q = LocalPoint(0.1#, 0.06#, 0.0#)
10223     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10224     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10226     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10227     EndEntity
10228     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10229     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10230     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10234     doc.SketchManager.InsertSketch True
10235     Set feature = NewestFeature()
10236     Remember "0", feature
10237     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10240     doc.ClearSelection2 True
10241     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10242     Remember "1", feature
10243     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10246     doc.ClearSelection2 True
10247     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10248     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0)
10249     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10257     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10260     doc.ClearSelection2 True
10261     StartSketch "XY", Nothing, 0.0#
10262     p = LocalPoint(0.0#, 0.0#, 0.0#)
10263     q = LocalPoint(0.1#, 0.06#, 0.0#)
10264     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10265     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10267     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10268     EndEntity
10269     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10270     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10271     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10273     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10275     doc.SketchManager.InsertSketch True
10276     Set feature = NewestFeature()
10277     Remember "0", feature
10278     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10281     doc.ClearSelection2 True
10282     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10283     Remember "1", feature
10284     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10289     doc.ClearSelection2 True
10290     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
10291     Set feature = BreakCornerFeature(0.003#)
10292     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10300     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10303     doc.ClearSelection2 True
10304     StartSketch "XY", Nothing, 0.0#
10305     p = LocalPoint(0.0#, 0.0#, 0.0#)
10306     q = LocalPoint(0.1#, 0.06#, 0.0#)
10307     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10308     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10310     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10311     EndEntity
10312     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10313     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10314     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10316     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10318     doc.SketchManager.InsertSketch True
10319     Set feature = NewestFeature()
10320     Remember "0", feature
10321     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10324     doc.ClearSelection2 True
10325     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10326     Remember "1", feature
10327     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10330     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10332     doc.ClearSelection2 True
10333     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
10334     Set feature = BreakCornerFeature(0.005#)
10335     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10343     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10346     doc.ClearSelection2 True
10347     StartSketch "XY", Nothing, 0.0#
10348     p = LocalPoint(0.0#, 0.0#, 0.0#)
10349     q = LocalPoint(0.1#, 0.06#, 0.0#)
10350     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10351     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10353     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10354     EndEntity
10355     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10356     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10357     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10359     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10361     doc.SketchManager.InsertSketch True
10362     Set feature = NewestFeature()
10363     Remember "0", feature
10364     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10367     doc.ClearSelection2 True
10368     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10369     Remember "1", feature
10370     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10375     doc.ClearSelection2 True
10376     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
10377     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
10378     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
10379     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
10380     Set feature = BreakCornerFeature(0.003#)
10381     Remember "2", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10390     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10391     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10393     doc.ClearSelection2 True
10394     StartSketch "XY", Nothing, 0.0#
10395     p = LocalPoint(0.0#, 0.0#, 0.0#)
10396     q = LocalPoint(0.1#, 0.06#, 0.0#)
10397     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10398     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10400     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10401     EndEntity
10402     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10403     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10404     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10406     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10408     doc.SketchManager.InsertSketch True
10409     Set feature = NewestFeature()
10410     Remember "0", feature
10411     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10414     doc.ClearSelection2 True
10415     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10416     Remember "1", feature
10417     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10420     doc.ClearSelection2 True
10421     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10422     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10424     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10425     Remember "hole", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10436     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10439     doc.ClearSelection2 True
10440     StartSketch "XY", Nothing, 0.0#
10441     p = LocalPoint(0.0#, 0.0#, 0.0#)
10442     q = LocalPoint(0.1#, 0.06#, 0.0#)
10443     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10444     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10446     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10447     EndEntity
10448     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10449     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10450     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10452     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10454     doc.SketchManager.InsertSketch True
10455     Set feature = NewestFeature()
10456     Remember "0", feature
10457     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10460     doc.ClearSelection2 True
10461     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10462     Remember "1", feature
10463     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10466     doc.ClearSelection2 True
10467     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10468     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10470     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10471     Remember "hole", feature
10472     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10475     doc.ClearSelection2 True
10476     Set axis1 = WorldAxis(1, 0, 0)
10477     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10479     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10481     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10483     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10484     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10486     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10488     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10489     Remember "pattern", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10500     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10503     doc.ClearSelection2 True
10504     StartSketch "XY", Nothing, 0.0#
10505     p = LocalPoint(0.0#, 0.0#, 0.0#)
10506     q = LocalPoint(0.1#, 0.06#, 0.0#)
10507     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10508     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10510     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10511     EndEntity
10512     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10513     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10514     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10516     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10518     doc.SketchManager.InsertSketch True
10519     Set feature = NewestFeature()
10520     Remember "0", feature
10521     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10524     doc.ClearSelection2 True
10525     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10526     Remember "1", feature
10527     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10530     doc.ClearSelection2 True
10531     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10532     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10534     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10535     Remember "hole", feature
10536     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10539     doc.ClearSelection2 True
10540     Set axis1 = WorldAxis(1, 0, 0)
10541     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10543     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10545     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10547     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10548     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10550     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10552     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10553     Remember "pattern", feature
10554     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
10555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10557     doc.ClearSelection2 True
10558     Set feature = ReferencePlane("YZ", 0.05#)
10559     Remember "4", feature
10560     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
10561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10563     doc.ClearSelection2 True
10564     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
10566     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10568     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
10569     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10571     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
10572     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10574     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
10576     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
10577     Remember "5", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10588     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10591     doc.ClearSelection2 True
10592     StartSketch "XY", Nothing, 0.0#
10593     p = LocalPoint(0.0#, 0.0#, 0.0#)
10594     q = LocalPoint(0.1#, 0.06#, 0.0#)
10595     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10596     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10598     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10599     EndEntity
10600     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10601     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10602     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10604     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10606     doc.SketchManager.InsertSketch True
10607     Set feature = NewestFeature()
10608     Remember "0", feature
10609     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10612     doc.ClearSelection2 True
10613     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10614     Remember "1", feature
10615     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10618     doc.ClearSelection2 True
10619     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10620     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10622     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10623     Remember "hole", feature
10624     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10627     doc.ClearSelection2 True
10628     Set axis1 = WorldAxis(1, 0, 0)
10629     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10631     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10633     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10635     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10636     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10638     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10640     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10641     Remember "pattern", feature
10642     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
10643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10645     doc.ClearSelection2 True
10646     Set feature = ReferencePlane("YZ", 0.05#)
10647     Remember "4", feature
10648     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
10649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10651     doc.ClearSelection2 True
10652     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
10654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10656     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
10657     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10659     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
10660     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10662     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
10664     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
10665     Remember "5", feature
10666     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10669     doc.ClearSelection2 True
10670     Set feature = FoldedFlatPattern()
10671     Remember "6", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
10677     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10680     doc.ClearSelection2 True
10681     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10682     Set feature = InsertComponent("P01a", "block", transform, True)
10683     Remember "0", feature
10684     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10687     doc.ClearSelection2 True
10688     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10689     Set feature = InsertComponent("P02a", "ring", transform, False)
10690     Remember "1", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
10696     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10699     doc.ClearSelection2 True
10700     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10701     Set feature = InsertComponent("P01a", "block", transform, True)
10702     Remember "0", feature
10703     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10706     doc.ClearSelection2 True
10707     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10708     Set feature = InsertComponent("P02a", "ring", transform, False)
10709     Remember "1", feature
10710     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
10711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10713     doc.ClearSelection2 True
10714     Set feature = components("block")
10715     Ground feature, False
10716     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
10722     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10725     doc.ClearSelection2 True
10726     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10727     Set feature = InsertComponent("P01a", "block", transform, True)
10728     Remember "0", feature
10729     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10732     doc.ClearSelection2 True
10733     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10734     Set feature = InsertComponent("P02a", "ring", transform, False)
10735     Remember "1", feature
10736     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
10737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10739     doc.ClearSelection2 True
10740     Set feature = components("ring")
10741     Ground feature, True
10742     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
10748     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10751     doc.ClearSelection2 True
10752     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10753     Set feature = InsertComponent("P01a", "block", transform, True)
10754     Remember "0", feature
10755     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10758     doc.ClearSelection2 True
10759     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10760     Set feature = InsertComponent("P02a", "ring", transform, False)
10761     Remember "1", feature
10762     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
10763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10765     doc.ClearSelection2 True
10766     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
10768     feature.Visible = 0
10769     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
10775     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10778     doc.ClearSelection2 True
10779     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10780     Set feature = InsertComponent("P01a", "block", transform, True)
10781     Remember "0", feature
10782     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10785     doc.ClearSelection2 True
10786     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10787     Set feature = InsertComponent("P02a", "ring", transform, False)
10788     Remember "1", feature
10789     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
10790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10792     doc.ClearSelection2 True
10793     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
10795     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
10796     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10802     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10805     doc.ClearSelection2 True
10806     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10807     Set feature = InsertComponent("P01a", "block", transform, True)
10808     Remember "0", feature
10809     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10812     doc.ClearSelection2 True
10813     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10814     Set feature = InsertComponent("P02a", "ring", transform, False)
10815     Remember "1", feature
10816     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10819     doc.ClearSelection2 True
10820     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10822     doc.ClearSelection2 True
10823     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10824     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10825     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10826     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10832     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10835     doc.ClearSelection2 True
10836     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10837     Set feature = InsertComponent("P01a", "block", transform, True)
10838     Remember "0", feature
10839     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10842     doc.ClearSelection2 True
10843     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10844     Set feature = InsertComponent("P02a", "ring", transform, False)
10845     Remember "1", feature
10846     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10849     doc.ClearSelection2 True
10850     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10852     doc.ClearSelection2 True
10853     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10854     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10855     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10856     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10862     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10865     doc.ClearSelection2 True
10866     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10867     Set feature = InsertComponent("P01a", "block", transform, True)
10868     Remember "0", feature
10869     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10872     doc.ClearSelection2 True
10873     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10874     Set feature = InsertComponent("P02a", "ring", transform, False)
10875     Remember "1", feature
10876     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10879     doc.ClearSelection2 True
10880     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10882     doc.ClearSelection2 True
10883     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10884     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10885     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10886     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10892     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10895     doc.ClearSelection2 True
10896     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10897     Set feature = InsertComponent("P01a", "block", transform, True)
10898     Remember "0", feature
10899     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10902     doc.ClearSelection2 True
10903     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10904     Set feature = InsertComponent("P02a", "ring", transform, False)
10905     Remember "1", feature
10906     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10909     doc.ClearSelection2 True
10910     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10912     doc.ClearSelection2 True
10913     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10914     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10915     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10916     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10922     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10925     doc.ClearSelection2 True
10926     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10927     Set feature = InsertComponent("P01a", "block", transform, True)
10928     Remember "0", feature
10929     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10932     doc.ClearSelection2 True
10933     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10934     Set feature = InsertComponent("P02a", "ring", transform, False)
10935     Remember "1", feature
10936     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10939     doc.ClearSelection2 True
10940     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10942     doc.ClearSelection2 True
10943     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10944     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10945     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10946     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10952     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10955     doc.ClearSelection2 True
10956     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10957     Set feature = InsertComponent("P01a", "block", transform, True)
10958     Remember "0", feature
10959     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10962     doc.ClearSelection2 True
10963     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10964     Set feature = InsertComponent("P02a", "ring", transform, False)
10965     Remember "1", feature
10966     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10969     doc.ClearSelection2 True
10970     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10972     doc.ClearSelection2 True
10973     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10974     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10975     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10976     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10982     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10985     doc.ClearSelection2 True
10986     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10987     Set feature = InsertComponent("P03a", "P03a", transform, True)
10988     Remember "0", feature
10989     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10992     doc.ClearSelection2 True
10993     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10994     Set feature = InsertComponent("P16a", "P16a", transform, False)
10995     Remember "1", feature
10996     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10999     doc.ClearSelection2 True
11000     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11002     doc.ClearSelection2 True
11003     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11004     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11005     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11006     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11008     doc.ClearSelection2 True
11009     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11010     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11011     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11012     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
11018     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11021     doc.ClearSelection2 True
11022     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11023     Set feature = InsertComponent("P03a", "P03a", transform, True)
11024     Remember "0", feature
11025     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11028     doc.ClearSelection2 True
11029     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11030     Set feature = InsertComponent("P16a", "P16a", transform, False)
11031     Remember "1", feature
11032     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11035     doc.ClearSelection2 True
11036     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11038     doc.ClearSelection2 True
11039     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11040     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11041     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11042     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11044     doc.ClearSelection2 True
11045     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11046     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11047     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11048     Remember "2", feature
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
11060     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11063     doc.ClearSelection2 True
11064     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11065     Set feature = InsertComponent("P01a", "P01a", transform, True)
11066     Remember "0", feature
11067     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11070     doc.ClearSelection2 True
11071     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11072     Set feature = InsertComponent("P16a", "P16a", transform, False)
11073     Remember "1", feature
11074     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11077     doc.ClearSelection2 True
11078     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11079     tangentTry = 0
11080     tangentAlign = 1
11081     tangentLog = ""
11082     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11084         doc.ClearSelection2 True
11085         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11086         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11087         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11088         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
11089         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
11090         If tangentOk Then Exit Do
11091         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
11092         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11094         doc.EditUndo2 1
11095         tangentAlign = 1 - tangentAlign
11096         tangentTry = tangentTry + 1
    Loop
11098     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
11099     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
11100     Remember "2", feature
End Sub

Private Sub Build89()
    Dim feature As Object
    Dim transform As Variant
    Dim tangentTry As Long
    Dim tangentAlign As Long
    Dim tangentLog As String
    Dim tangentText As String
    Dim tangentOk As Boolean
    Dim tangentRadius As Double
11112     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11115     doc.ClearSelection2 True
11116     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11117     Set feature = InsertComponent("P01a", "P01a", transform, True)
11118     Remember "0", feature
11119     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11122     doc.ClearSelection2 True
11123     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11124     Set feature = InsertComponent("P16a", "P16a", transform, False)
11125     Remember "1", feature
11126     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11129     doc.ClearSelection2 True
11130     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11131     tangentTry = 0
11132     tangentAlign = 0
11133     tangentLog = ""
11134     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11136         doc.ClearSelection2 True
11137         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11138         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11139         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11140         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
11141         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
11142         If tangentOk Then Exit Do
11143         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
11144         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11146         doc.EditUndo2 1
11147         tangentAlign = 1 - tangentAlign
11148         tangentTry = tangentTry + 1
    Loop
11150     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
11151     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
11152     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
11161     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11164     doc.ClearSelection2 True
11165     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11166     Set feature = InsertComponent("P01a", "block", transform, True)
11167     Remember "0", feature
11168     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11171     doc.ClearSelection2 True
11172     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11173     Set feature = InsertComponent("P02a", "ring", transform, False)
11174     Remember "1", feature
11175     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
11176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11178     doc.ClearSelection2 True
11179     Set axis1 = WorldAxis(1, 0, 0)
11180     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11182     doc.ClearSelection2 True
11183     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
11185     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
11187     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
11189     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11191     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11193     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11195     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
11196     Remember "2", feature
End Sub

Private Sub Build91()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
11205     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11208     doc.ClearSelection2 True
11209     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11210     Set feature = InsertComponent("P01a", "block", transform, True)
11211     Remember "0", feature
11212     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11215     doc.ClearSelection2 True
11216     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11217     Set feature = InsertComponent("P02a", "ring", transform, False)
11218     Remember "1", feature
11219     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
11220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11222     doc.ClearSelection2 True
11223     Set axis1 = WorldAxis(1, 0, 0)
11224     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11226     doc.ClearSelection2 True
11227     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
11229     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
11231     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
11233     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11235     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11237     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11239     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
11240     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
11246     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11249     doc.ClearSelection2 True
11250     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11251     Set feature = InsertComponent("P01a", "block", transform, True)
11252     Remember "0", feature
11253     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11256     doc.ClearSelection2 True
11257     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11258     Set feature = InsertComponent("P02a", "ring", transform, False)
11259     Remember "1", feature
11260     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
11261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11263     doc.ClearSelection2 True
11264     AddConfigurationState "second", Array("ring"), "master"
11265     Set feature = lastFeature
11266     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
11272     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11275     doc.ClearSelection2 True
11276     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11277     Set feature = InsertComponent("P01a", "block", transform, True)
11278     Remember "0", feature
11279     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11282     doc.ClearSelection2 True
11283     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11284     Set feature = InsertComponent("P02a", "ring", transform, False)
11285     Remember "1", feature
11286     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
11287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11289     doc.ClearSelection2 True
11290     AddConfigurationState "second", Array("ring"), "second"
11291     Set feature = lastFeature
11292     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
11298     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11301     doc.ClearSelection2 True
11302     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11303     Set feature = InsertComponent("P01a", "block", transform, True)
11304     Remember "0", feature
11305     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11308     doc.ClearSelection2 True
11309     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11310     Set feature = InsertComponent("P02a", "ring", transform, False)
11311     Remember "1", feature
11312     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
11313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11315     doc.ClearSelection2 True
11316     AddDisplayStateState "View1", Array("ring"), "Default"
11317     Set feature = lastFeature
11318     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim transform As Variant
11324     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11327     doc.ClearSelection2 True
11328     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11329     Set feature = InsertComponent("P01a", "block", transform, True)
11330     Remember "0", feature
11331     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11334     doc.ClearSelection2 True
11335     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11336     Set feature = InsertComponent("P02a", "ring", transform, False)
11337     Remember "1", feature
11338     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
11339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11341     doc.ClearSelection2 True
11342     AddDisplayStateState "View1", Array("ring"), "View1"
11343     Set feature = lastFeature
11344     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
11351     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11354     doc.ClearSelection2 True
11355     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11356     Set feature = InsertComponent("P01a", "block", transform, True)
11357     Remember "0", feature
11358     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11361     doc.ClearSelection2 True
11362     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11363     Set feature = InsertComponent("P02a", "ring", transform, False)
11364     Remember "1", feature
11365     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
11366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11368     doc.ClearSelection2 True
11369     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
11371     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
11373     doc.GraphicsRedraw2
11374     Set feature = lastFeature
11375     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
11382     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11385     doc.ClearSelection2 True
11386     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11387     Set feature = InsertComponent("P01a", "block", transform, True)
11388     Remember "0", feature
11389     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11392     doc.ClearSelection2 True
11393     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11394     Set feature = InsertComponent("P02a", "ring", transform, False)
11395     Remember "1", feature
11396     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
11397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11399     doc.ClearSelection2 True
11400     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
11402     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
11404     doc.GraphicsRedraw2
11405     Set feature = lastFeature
11406     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim transform As Variant
11412     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11415     doc.ClearSelection2 True
11416     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11417     Set feature = InsertComponent("P01a", "block", transform, True)
11418     Remember "0", feature
11419     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11422     doc.ClearSelection2 True
11423     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
11424     Set feature = InsertComponent("P01a", "block2", transform, False)
11425     Remember "1", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim transform As Variant
11431     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11434     doc.ClearSelection2 True
11435     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11436     Set feature = InsertComponent("P01a", "block", transform, True)
11437     Remember "0", feature
11438     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 20], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""X"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11441     doc.ClearSelection2 True
11442     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.04#, 0.0#, 0.02#, 1, 0, 0, 0)
11443     Set feature = InsertComponent("P01a", "block2", transform, False)
11444     Remember "1", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim transform As Variant
11450     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11453     doc.ClearSelection2 True
11454     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11455     Set feature = InsertComponent("P01a", "block", transform, True)
11456     Remember "0", feature
11457     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Y"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11460     doc.ClearSelection2 True
11461     transform = Array(0.0#, 0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
11462     Set feature = InsertComponent("P01a", "block2", transform, False)
11463     Remember "1", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim transform As Variant
11469     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11472     doc.ClearSelection2 True
11473     BeginSubassembly "A12-sub"
11474     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11477     doc.ClearSelection2 True
11478     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11479     Set feature = InsertComponent("P01a", "block", transform, True)
11480     Remember "0", feature
11481     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11482     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11484     doc.ClearSelection2 True
11485     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11486     Set feature = InsertComponent("P16a", "pin", transform, True)
11487     Remember "1", feature
11488     EndSubassembly "A12-sub"
11489     Set feature = doc
11490     Remember "0", feature
11491     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11494     doc.ClearSelection2 True
11495     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11496     Set feature = InsertComponent("P02a", "ring", transform, True)
11497     Remember "1", feature
11498     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11501     doc.ClearSelection2 True
11502     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11503     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
11504     Remember "2", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim transform As Variant
11510     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11513     doc.ClearSelection2 True
11514     BeginSubassembly "A12-sub"
11515     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11518     doc.ClearSelection2 True
11519     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11520     Set feature = InsertComponent("P01a", "block", transform, True)
11521     Remember "0", feature
11522     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11525     doc.ClearSelection2 True
11526     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11527     Set feature = InsertComponent("P16a", "pin", transform, True)
11528     Remember "1", feature
11529     EndSubassembly "A12-sub"
11530     Set feature = doc
11531     Remember "0", feature
11532     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11535     doc.ClearSelection2 True
11536     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11537     Set feature = InsertComponent("P02a", "ring", transform, True)
11538     Remember "1", feature
11539     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": true, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11542     doc.ClearSelection2 True
11543     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11544     Set feature = InsertSubassembly("A12-sub", "sub", transform, True)
11545     Remember "2", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim transform As Variant
11551     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11554     doc.ClearSelection2 True
11555     BeginSubassembly "A12-sub"
11556     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11559     doc.ClearSelection2 True
11560     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11561     Set feature = InsertComponent("P01a", "block", transform, True)
11562     Remember "0", feature
11563     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11566     doc.ClearSelection2 True
11567     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11568     Set feature = InsertComponent("P16a", "pin", transform, True)
11569     Remember "1", feature
11570     EndSubassembly "A12-sub"
11571     Set feature = doc
11572     Remember "0", feature
11573     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11576     doc.ClearSelection2 True
11577     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11578     Set feature = InsertComponent("P02a", "ring", transform, True)
11579     Remember "1", feature
11580     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11583     doc.ClearSelection2 True
11584     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11585     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
11586     Remember "2", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim transform As Variant
11592     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11595     doc.ClearSelection2 True
11596     BeginSubassembly "A13-pair"
11597     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11600     doc.ClearSelection2 True
11601     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11602     Set feature = InsertComponent("P01a", "block", transform, True)
11603     Remember "0", feature
11604     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11607     doc.ClearSelection2 True
11608     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11609     Set feature = InsertComponent("P16a", "pin", transform, True)
11610     Remember "1", feature
11611     EndSubassembly "A13-pair"
11612     Set feature = doc
11613     Remember "0", feature
11614     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11617     doc.ClearSelection2 True
11618     BeginSubassembly "A13-mid"
11619     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11622     doc.ClearSelection2 True
11623     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11624     Set feature = InsertComponent("P02a", "ring", transform, True)
11625     Remember "0", feature
11626     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11629     doc.ClearSelection2 True
11630     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11631     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
11632     Remember "1", feature
11633     EndSubassembly "A13-mid"
11634     Set feature = doc
11635     Remember "1", feature
11636     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11639     doc.ClearSelection2 True
11640     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11641     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
11642     Remember "2", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim transform As Variant
11648     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11651     doc.ClearSelection2 True
11652     BeginSubassembly "A13-pair"
11653     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11656     doc.ClearSelection2 True
11657     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11658     Set feature = InsertComponent("P01a", "block", transform, True)
11659     Remember "0", feature
11660     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11663     doc.ClearSelection2 True
11664     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11665     Set feature = InsertComponent("P16a", "pin", transform, True)
11666     Remember "1", feature
11667     EndSubassembly "A13-pair"
11668     Set feature = doc
11669     Remember "0", feature
11670     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11673     doc.ClearSelection2 True
11674     BeginSubassembly "A13-mid"
11675     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11678     doc.ClearSelection2 True
11679     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11680     Set feature = InsertComponent("P02a", "ring", transform, True)
11681     Remember "0", feature
11682     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11685     doc.ClearSelection2 True
11686     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11687     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
11688     Remember "1", feature
11689     EndSubassembly "A13-mid"
11690     Set feature = doc
11691     Remember "1", feature
11692     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11695     doc.ClearSelection2 True
11696     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11697     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
11698     Remember "2", feature
11699     apiInputs = "op=3 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [80, 0, 0], ""grounded"": false, ""name"": ""mid2"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11702     doc.ClearSelection2 True
11703     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.08#, 0.0#, 0.0#, 1, 0, 0, 0)
11704     Set feature = InsertSubassembly("A13-mid", "mid2", transform, False)
11705     Remember "3", feature
End Sub

Private Sub Build106()
    Dim feature As Object
    Dim transform As Variant
11711     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11714     doc.ClearSelection2 True
11715     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11716     Set feature = InsertComponent("P01a", "block", transform, True)
11717     Remember "0", feature
11718     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11721     doc.ClearSelection2 True
11722     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11723     Set feature = InsertComponent("P01a", "block2", transform, False)
11724     Remember "1", feature
11725     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11728     doc.ClearSelection2 True
11729     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11731     doc.ClearSelection2 True
11732     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11733     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11734     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11735     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11736     Remember "2", feature
11737     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11740     doc.ClearSelection2 True
11741     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11743     doc.ClearSelection2 True
11744     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11745     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11746     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11747     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11748     Remember "3", feature
11749     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11752     doc.ClearSelection2 True
11753     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11755     doc.ClearSelection2 True
11756     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11757     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
11758     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11759     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11760     Remember "4", feature
End Sub

Private Sub Build107()
    Dim feature As Object
    Dim transform As Variant
11766     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11769     doc.ClearSelection2 True
11770     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11771     Set feature = InsertComponent("P01a", "block", transform, True)
11772     Remember "0", feature
11773     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [5, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11776     doc.ClearSelection2 True
11777     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.005#, 0.0#, 0.01#, 1, 0, 0, 0)
11778     Set feature = InsertComponent("P01a", "block2", transform, False)
11779     Remember "1", feature
11780     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11783     doc.ClearSelection2 True
11784     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11786     doc.ClearSelection2 True
11787     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11788     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11789     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11790     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11791     Remember "2", feature
11792     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
11793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11795     doc.ClearSelection2 True
11796     callInputs = "mate block2-rigid-2 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11798     doc.ClearSelection2 True
11799     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11800     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11801     Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower", 5, 0, False, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11802     If feature Is Nothing Then
11803         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
11805         doc.ClearSelection2 True
11806         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11807         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11808         Set feature = TryMate("block2-rigid-2", 1, "limits 0", 5, 0, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11809         If Not feature Is Nothing Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
11811     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11812     If PoseError("block2") > 0.00001 Then
11813         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11815         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
11817         doc.ClearSelection2 True
11818         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11819         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11820         Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower, flip", 5, 0, True, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11821         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
11823             doc.ClearSelection2 True
11824             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11825             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11826             Set feature = TryMate("block2-rigid-2", 1, "limits 0, flip", 5, 0, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
11828         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-rigid-2"
11829         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
11831     Remember "3", feature
11832     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11835     doc.ClearSelection2 True
11836     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11838     doc.ClearSelection2 True
11839     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11840     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
11841     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11842     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11843     Remember "4", feature
End Sub

Private Sub Build108()
    Dim feature As Object
    Dim transform As Variant
11849     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11852     doc.ClearSelection2 True
11853     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11854     Set feature = InsertComponent("P01a", "block", transform, True)
11855     Remember "0", feature
11856     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11859     doc.ClearSelection2 True
11860     transform = Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11861     Set feature = InsertComponent("P01a", "block2", transform, False)
11862     Remember "1", feature
11863     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11866     doc.ClearSelection2 True
11867     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11869     doc.ClearSelection2 True
11870     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11871     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11872     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11873     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11874     Remember "2", feature
11875     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11878     doc.ClearSelection2 True
11879     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11881     doc.ClearSelection2 True
11882     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11883     Pick ComponentGeom("block2", "face", -0.01#, 0.0#, 0.005#, -1, 0, 0), True, 1
11884     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11885     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11886     Remember "3", feature
11887     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11890     doc.ClearSelection2 True
11891     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11893     doc.ClearSelection2 True
11894     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11895     Pick ComponentGeom("block2", "face", 0.0#, -0.015#, 0.005#, 0, -1, 0), True, 1
11896     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11897     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11898     Remember "4", feature
End Sub

Private Sub Build109()
    Dim feature As Object
    Dim transform As Variant
11904     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11907     doc.ClearSelection2 True
11908     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11909     Set feature = InsertComponent("P02a", "ring", transform, True)
11910     Remember "0", feature
11911     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11914     doc.ClearSelection2 True
11915     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11916     Set feature = InsertComponent("P01a", "block", transform, False)
11917     Remember "1", feature
11918     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11921     doc.ClearSelection2 True
11922     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
11924     doc.ClearSelection2 True
11925     PickReference "block", "Origin", False
11926     PickReference "ring", "Origin", True
11927     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11928     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
11929     Remember "2", feature
11930     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11933     doc.ClearSelection2 True
11934     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11936     doc.ClearSelection2 True
11937     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11938     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
11939     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11940     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
11941     Remember "3", feature
11942     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
11943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11945     doc.ClearSelection2 True
11946     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
11948     doc.ClearSelection2 True
11949     PickReference "block", "Right", False
11950     PickReference "ring", "Right", True
11951     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
11952     If feature Is Nothing Then
11953         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
11955         doc.ClearSelection2 True
11956         PickReference "block", "Right", False
11957         PickReference "ring", "Right", True
11958         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11959         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
11961     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
11962     Remember "4", feature
End Sub

Private Sub Build110()
    Dim feature As Object
    Dim transform As Variant
11968     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11971     doc.ClearSelection2 True
11972     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11973     Set feature = InsertComponent("P02a", "ring", transform, True)
11974     Remember "0", feature
11975     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11978     doc.ClearSelection2 True
11979     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11980     Set feature = InsertComponent("P01a", "block", transform, False)
11981     Remember "1", feature
11982     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11985     doc.ClearSelection2 True
11986     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
11988     doc.ClearSelection2 True
11989     PickReference "block", "Origin", False
11990     PickReference "ring", "Origin", True
11991     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11992     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
11993     Remember "2", feature
11994     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11997     doc.ClearSelection2 True
11998     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12000     doc.ClearSelection2 True
12001     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12002     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12003     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12004     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12005     Remember "3", feature
12006     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12009     doc.ClearSelection2 True
12010     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12012     doc.ClearSelection2 True
12013     PickReference "block", "Right", False
12014     PickReference "ring", "Right", True
12015     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
12016     If feature Is Nothing Then
12017         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12019         doc.ClearSelection2 True
12020         PickReference "block", "Right", False
12021         PickReference "ring", "Right", True
12022         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12023         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12025     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12026     Remember "4", feature
End Sub

Private Sub Build111()
    Dim feature As Object
    Dim transform As Variant
12032     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12035     doc.ClearSelection2 True
12036     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12037     Set feature = InsertComponent("P02a", "ring", transform, True)
12038     Remember "0", feature
12039     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12042     doc.ClearSelection2 True
12043     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12044     Set feature = InsertComponent("P01a", "block", transform, False)
12045     Remember "1", feature
12046     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12049     doc.ClearSelection2 True
12050     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12052     doc.ClearSelection2 True
12053     PickReference "block", "Origin", False
12054     PickReference "ring", "Origin", True
12055     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12056     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12057     Remember "2", feature
12058     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12061     doc.ClearSelection2 True
12062     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12064     doc.ClearSelection2 True
12065     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12066     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12067     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12068     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12069     Remember "3", feature
12070     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 180, ""min"": 0, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12073     doc.ClearSelection2 True
12074     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12076     doc.ClearSelection2 True
12077     PickReference "block", "Right", False
12078     PickReference "ring", "Right", True
12079     Set feature = TryMate("block-revolute-3", 0, "limits 0..3.14159", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 3.141592653589793#, 0.0#, False, False, 0)
12080     If feature Is Nothing Then
12081         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12083         doc.ClearSelection2 True
12084         PickReference "block", "Right", False
12085         PickReference "ring", "Right", True
12086         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12087         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12089     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12090     Remember "4", feature
End Sub

Private Sub Build112()
    Dim feature As Object
    Dim transform As Variant
12096     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12099     doc.ClearSelection2 True
12100     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12101     Set feature = InsertComponent("P01a", "block", transform, True)
12102     Remember "0", feature
12103     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12106     doc.ClearSelection2 True
12107     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12108     Set feature = InsertComponent("P01a", "block2", transform, False)
12109     Remember "1", feature
12110     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12113     doc.ClearSelection2 True
12114     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12116     doc.ClearSelection2 True
12117     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12118     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12119     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12120     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12121     Remember "2", feature
12122     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12125     doc.ClearSelection2 True
12126     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12128     doc.ClearSelection2 True
12129     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12130     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12131     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12132     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12133     Remember "3", feature
12134     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12137     doc.ClearSelection2 True
12138     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12140     doc.ClearSelection2 True
12141     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12142     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12143     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12144     If feature Is Nothing Then
12145         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12147         doc.ClearSelection2 True
12148         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12149         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12150         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12151         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12153     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12154     If PoseError("block2") > 0.00001 Then
12155         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12157         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12159         doc.ClearSelection2 True
12160         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12161         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12162         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12163         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12165             doc.ClearSelection2 True
12166             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12167             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12168             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12170         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12171         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12173     Remember "4", feature
End Sub

Private Sub Build113()
    Dim feature As Object
    Dim transform As Variant
12179     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12182     doc.ClearSelection2 True
12183     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12184     Set feature = InsertComponent("P01a", "block", transform, True)
12185     Remember "0", feature
12186     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12189     doc.ClearSelection2 True
12190     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.02#, 0.0#, 0.01#, 1, 0, 0, 0)
12191     Set feature = InsertComponent("P01a", "block2", transform, False)
12192     Remember "1", feature
12193     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12196     doc.ClearSelection2 True
12197     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12199     doc.ClearSelection2 True
12200     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12201     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12202     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12203     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12204     Remember "2", feature
12205     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12208     doc.ClearSelection2 True
12209     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12211     doc.ClearSelection2 True
12212     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12213     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12214     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12215     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12216     Remember "3", feature
12217     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
12218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12220     doc.ClearSelection2 True
12221     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12223     doc.ClearSelection2 True
12224     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12225     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12226     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12227     If feature Is Nothing Then
12228         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12230         doc.ClearSelection2 True
12231         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12232         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12233         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12234         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12236     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12237     If PoseError("block2") > 0.00001 Then
12238         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12240         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12242         doc.ClearSelection2 True
12243         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12244         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12245         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12246         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12248             doc.ClearSelection2 True
12249             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12250             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12251             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12253         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12254         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12256     Remember "4", feature
End Sub

Private Sub Build114()
    Dim feature As Object
    Dim transform As Variant
12262     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12265     doc.ClearSelection2 True
12266     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12267     Set feature = InsertComponent("P01a", "block", transform, True)
12268     Remember "0", feature
12269     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12272     doc.ClearSelection2 True
12273     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.01#, 1, 0, 0, 0)
12274     Set feature = InsertComponent("P01a", "block2", transform, False)
12275     Remember "1", feature
12276     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12279     doc.ClearSelection2 True
12280     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12282     doc.ClearSelection2 True
12283     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12284     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12285     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12286     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12287     Remember "2", feature
12288     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12291     doc.ClearSelection2 True
12292     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12294     doc.ClearSelection2 True
12295     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12296     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12297     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12298     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12299     Remember "3", feature
12300     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 40, ""min"": 0, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 40}, ""kind"": ""assembly""}"
12301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12303     doc.ClearSelection2 True
12304     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12306     doc.ClearSelection2 True
12307     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12308     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12309     Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04", 5, 0, False, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12310     If feature Is Nothing Then
12311         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12313         doc.ClearSelection2 True
12314         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12315         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12316         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12317         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12319     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12320     If PoseError("block2") > 0.00001 Then
12321         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12323         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12325         doc.ClearSelection2 True
12326         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12327         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12328         Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12329         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12331             doc.ClearSelection2 True
12332             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12333             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12334             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12336         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12337         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12339     Remember "4", feature
End Sub

Private Sub Build115()
    Dim feature As Object
    Dim transform As Variant
12345     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12348     doc.ClearSelection2 True
12349     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12350     Set feature = InsertComponent("P02a", "ring", transform, True)
12351     Remember "0", feature
12352     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12355     doc.ClearSelection2 True
12356     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12357     Set feature = InsertComponent("P01a", "block", transform, False)
12358     Remember "1", feature
12359     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12362     doc.ClearSelection2 True
12363     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12365     doc.ClearSelection2 True
12366     PickReference "block", "Origin", False
12367     PickReference "ring", "Right", True
12368     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12369     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
12370     Remember "2", feature
12371     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12372     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12374     doc.ClearSelection2 True
12375     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12377     doc.ClearSelection2 True
12378     PickReference "block", "Origin", False
12379     PickReference "ring", "Top", True
12380     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12381     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
12382     Remember "3", feature
12383     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12386     doc.ClearSelection2 True
12387     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12389     doc.ClearSelection2 True
12390     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12391     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12392     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12393     If feature Is Nothing Then
12394         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12396         doc.ClearSelection2 True
12397         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12398         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12399         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12400         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12402     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
12403     If PoseError("block") > 0.00001 Then
12404         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12406         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12408         doc.ClearSelection2 True
12409         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12410         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12411         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12412         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12414             doc.ClearSelection2 True
12415             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12416             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12417             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12419         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
12420         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12422     Remember "4", feature
End Sub

Private Sub Build116()
    Dim feature As Object
    Dim transform As Variant
12428     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12431     doc.ClearSelection2 True
12432     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12433     Set feature = InsertComponent("P02a", "ring", transform, True)
12434     Remember "0", feature
12435     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 35], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12438     doc.ClearSelection2 True
12439     transform = Array(0.707106781187#, 0.707106781187#, 0.0#, -0.707106781187#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.035#, 1, 0, 0, 0)
12440     Set feature = InsertComponent("P01a", "block", transform, False)
12441     Remember "1", feature
12442     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12445     doc.ClearSelection2 True
12446     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12448     doc.ClearSelection2 True
12449     PickReference "block", "Origin", False
12450     PickReference "ring", "Right", True
12451     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12452     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
12453     Remember "2", feature
12454     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12457     doc.ClearSelection2 True
12458     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12460     doc.ClearSelection2 True
12461     PickReference "block", "Origin", False
12462     PickReference "ring", "Top", True
12463     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12464     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
12465     Remember "3", feature
12466     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 35}, ""kind"": ""assembly""}"
12467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12469     doc.ClearSelection2 True
12470     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12472     doc.ClearSelection2 True
12473     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12474     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12475     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12476     If feature Is Nothing Then
12477         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12479         doc.ClearSelection2 True
12480         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12481         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12482         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12483         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12485     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
12486     If PoseError("block") > 0.00001 Then
12487         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12489         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12491         doc.ClearSelection2 True
12492         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12493         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12494         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12495         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12497             doc.ClearSelection2 True
12498             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12499             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12500             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12502         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
12503         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12505     Remember "4", feature
End Sub

Private Sub Build117()
    Dim feature As Object
    Dim transform As Variant
12511     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12514     doc.ClearSelection2 True
12515     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12516     Set feature = InsertComponent("P01a", "block", transform, True)
12517     Remember "0", feature
12518     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12521     doc.ClearSelection2 True
12522     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12523     Set feature = InsertComponent("P01a", "block2", transform, False)
12524     Remember "1", feature
12525     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12528     doc.ClearSelection2 True
12529     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12531     doc.ClearSelection2 True
12532     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12533     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12534     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12535     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12536     Remember "2", feature
12537     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12540     doc.ClearSelection2 True
12541     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12543     doc.ClearSelection2 True
12544     PickReference "block", "Right", False
12545     PickReference "block2", "Origin", True
12546     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12547     If feature Is Nothing Then
12548         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12550         doc.ClearSelection2 True
12551         PickReference "block", "Right", False
12552         PickReference "block2", "Origin", True
12553         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12554         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12556     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12557     If PoseError("block2") > 0.00001 Then
12558         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12560         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12562         doc.ClearSelection2 True
12563         PickReference "block", "Right", False
12564         PickReference "block2", "Origin", True
12565         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12566         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12568             doc.ClearSelection2 True
12569             PickReference "block", "Right", False
12570             PickReference "block2", "Origin", True
12571             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12573         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12574         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12576     Remember "3", feature
12577     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12580     doc.ClearSelection2 True
12581     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12583     doc.ClearSelection2 True
12584     PickReference "block", "Top", False
12585     PickReference "block2", "Origin", True
12586     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12587     If feature Is Nothing Then
12588         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12590         doc.ClearSelection2 True
12591         PickReference "block", "Top", False
12592         PickReference "block2", "Origin", True
12593         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12594         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12596     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12597     If PoseError("block2") > 0.00001 Then
12598         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12600         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12602         doc.ClearSelection2 True
12603         PickReference "block", "Top", False
12604         PickReference "block2", "Origin", True
12605         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12606         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12608             doc.ClearSelection2 True
12609             PickReference "block", "Top", False
12610             PickReference "block2", "Origin", True
12611             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12613         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12614         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12616     Remember "4", feature
12617     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
12618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12620     doc.ClearSelection2 True
12621     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12623     doc.ClearSelection2 True
12624     PickReference "block2", "Right", False
12625     PickReference "block", "Right", True
12626     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12627     If feature Is Nothing Then
12628         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12630         doc.ClearSelection2 True
12631         PickReference "block2", "Right", False
12632         PickReference "block", "Right", True
12633         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12634         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12636     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12637     Remember "5", feature
End Sub

Private Sub Build118()
    Dim feature As Object
    Dim transform As Variant
12643     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12646     doc.ClearSelection2 True
12647     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12648     Set feature = InsertComponent("P01a", "block", transform, True)
12649     Remember "0", feature
12650     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [15, 5, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12653     doc.ClearSelection2 True
12654     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.015#, 0.005#, 0.01#, 1, 0, 0, 0)
12655     Set feature = InsertComponent("P01a", "block2", transform, False)
12656     Remember "1", feature
12657     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12660     doc.ClearSelection2 True
12661     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12663     doc.ClearSelection2 True
12664     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12665     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12666     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12667     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12668     Remember "2", feature
12669     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 15}, ""kind"": ""assembly""}"
12670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12672     doc.ClearSelection2 True
12673     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12675     doc.ClearSelection2 True
12676     PickReference "block", "Right", False
12677     PickReference "block2", "Origin", True
12678     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12679     If feature Is Nothing Then
12680         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12682         doc.ClearSelection2 True
12683         PickReference "block", "Right", False
12684         PickReference "block2", "Origin", True
12685         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12686         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12688     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12689     If PoseError("block2") > 0.00001 Then
12690         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12692         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12694         doc.ClearSelection2 True
12695         PickReference "block", "Right", False
12696         PickReference "block2", "Origin", True
12697         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12698         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12700             doc.ClearSelection2 True
12701             PickReference "block", "Right", False
12702             PickReference "block2", "Origin", True
12703             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12705         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12706         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12708     Remember "3", feature
12709     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
12710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12712     doc.ClearSelection2 True
12713     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12715     doc.ClearSelection2 True
12716     PickReference "block", "Top", False
12717     PickReference "block2", "Origin", True
12718     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12719     If feature Is Nothing Then
12720         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12722         doc.ClearSelection2 True
12723         PickReference "block", "Top", False
12724         PickReference "block2", "Origin", True
12725         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12726         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12728     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12729     If PoseError("block2") > 0.00001 Then
12730         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12732         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12734         doc.ClearSelection2 True
12735         PickReference "block", "Top", False
12736         PickReference "block2", "Origin", True
12737         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12738         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12740             doc.ClearSelection2 True
12741             PickReference "block", "Top", False
12742             PickReference "block2", "Origin", True
12743             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12745         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12746         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12748     Remember "4", feature
12749     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12752     doc.ClearSelection2 True
12753     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12755     doc.ClearSelection2 True
12756     PickReference "block2", "Right", False
12757     PickReference "block", "Right", True
12758     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12759     If feature Is Nothing Then
12760         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12762         doc.ClearSelection2 True
12763         PickReference "block2", "Right", False
12764         PickReference "block", "Right", True
12765         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12766         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12768     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12769     Remember "5", feature
End Sub

Private Sub Build119()
    Dim feature As Object
    Dim transform As Variant
12775     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12778     doc.ClearSelection2 True
12779     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12780     Set feature = InsertComponent("P01a", "block", transform, True)
12781     Remember "0", feature
12782     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, -20, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12785     doc.ClearSelection2 True
12786     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.02#, -0.02#, 0.01#, 1, 0, 0, 0)
12787     Set feature = InsertComponent("P01a", "block2", transform, False)
12788     Remember "1", feature
12789     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12792     doc.ClearSelection2 True
12793     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12795     doc.ClearSelection2 True
12796     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12797     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12798     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12799     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12800     Remember "2", feature
12801     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
12802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12804     doc.ClearSelection2 True
12805     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12807     doc.ClearSelection2 True
12808     PickReference "block", "Right", False
12809     PickReference "block2", "Origin", True
12810     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12811     If feature Is Nothing Then
12812         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12814         doc.ClearSelection2 True
12815         PickReference "block", "Right", False
12816         PickReference "block2", "Origin", True
12817         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12818         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12820     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12821     If PoseError("block2") > 0.00001 Then
12822         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12824         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12826         doc.ClearSelection2 True
12827         PickReference "block", "Right", False
12828         PickReference "block2", "Origin", True
12829         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12830         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12832             doc.ClearSelection2 True
12833             PickReference "block", "Right", False
12834             PickReference "block2", "Origin", True
12835             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12837         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12838         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12840     Remember "3", feature
12841     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": -20}, ""kind"": ""assembly""}"
12842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12844     doc.ClearSelection2 True
12845     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12847     doc.ClearSelection2 True
12848     PickReference "block", "Top", False
12849     PickReference "block2", "Origin", True
12850     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12851     If feature Is Nothing Then
12852         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12854         doc.ClearSelection2 True
12855         PickReference "block", "Top", False
12856         PickReference "block2", "Origin", True
12857         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12858         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12860     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12861     If PoseError("block2") > 0.00001 Then
12862         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12864         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12866         doc.ClearSelection2 True
12867         PickReference "block", "Top", False
12868         PickReference "block2", "Origin", True
12869         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12870         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12872             doc.ClearSelection2 True
12873             PickReference "block", "Top", False
12874             PickReference "block2", "Origin", True
12875             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12877         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12878         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12880     Remember "4", feature
12881     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12884     doc.ClearSelection2 True
12885     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12887     doc.ClearSelection2 True
12888     PickReference "block2", "Right", False
12889     PickReference "block", "Right", True
12890     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12891     If feature Is Nothing Then
12892         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12894         doc.ClearSelection2 True
12895         PickReference "block2", "Right", False
12896         PickReference "block", "Right", True
12897         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12898         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12900     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12901     Remember "5", feature
End Sub

Private Sub Build120()
    Dim feature As Object
    Dim transform As Variant
12907     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12910     doc.ClearSelection2 True
12911     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12912     Set feature = InsertComponent("P01a", "block", transform, True)
12913     Remember "0", feature
12914     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12917     doc.ClearSelection2 True
12918     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12919     Set feature = InsertComponent("P16a", "pin", transform, False)
12920     Remember "1", feature
12921     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12924     doc.ClearSelection2 True
12925     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12927     doc.ClearSelection2 True
12928     PickReference "pin", "Origin", False
12929     PickReference "", "Origin", True
12930     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12931     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
12932     Remember "2", feature
End Sub

Private Sub Build121()
    Dim feature As Object
    Dim transform As Variant
12938     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12941     doc.ClearSelection2 True
12942     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12943     Set feature = InsertComponent("P01a", "block", transform, True)
12944     Remember "0", feature
12945     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""X"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12948     doc.ClearSelection2 True
12949     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12950     Set feature = InsertComponent("P16a", "pin", transform, False)
12951     Remember "1", feature
12952     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12955     doc.ClearSelection2 True
12956     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12958     doc.ClearSelection2 True
12959     PickReference "pin", "Origin", False
12960     PickReference "", "Origin", True
12961     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12962     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
12963     Remember "2", feature
End Sub

Private Sub Build122()
    Dim feature As Object
    Dim transform As Variant
12969     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12972     doc.ClearSelection2 True
12973     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12974     Set feature = InsertComponent("P01a", "block", transform, True)
12975     Remember "0", feature
12976     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""Y"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12979     doc.ClearSelection2 True
12980     transform = Array(0.707106781187#, 0.0#, -0.707106781187#, 0.0#, 1.0#, 0.0#, 0.707106781187#, 0.0#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12981     Set feature = InsertComponent("P16a", "pin", transform, False)
12982     Remember "1", feature
12983     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12986     doc.ClearSelection2 True
12987     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12989     doc.ClearSelection2 True
12990     PickReference "pin", "Origin", False
12991     PickReference "", "Origin", True
12992     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12993     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
12994     Remember "2", feature
12995     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""plane"": ""Front""}, ""b"": {""plane"": ""Front""}, ""joint"": ""ball"", ""max"": 45, ""min"": 0, ""moving"": ""pin"", ""name"": ""pin-ball-2"", ""type"": ""limit_angle"", ""value"": 45}, ""kind"": ""assembly""}"
12996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12998     doc.ClearSelection2 True
12999     callInputs = "mate pin-ball-2 limit_angle a={""component"": ""pin"", ""plane"": ""Front""} b={""plane"": ""Front""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13001     doc.ClearSelection2 True
13002     PickReference "pin", "Front", False
13003     PickReference "", "Front", True
13004     Set feature = TryMate("pin-ball-2", 0, "limits 0..0.785398", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.0#, False, False, 0)
13005     If feature Is Nothing Then
13006         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13008         doc.ClearSelection2 True
13009         PickReference "pin", "Front", False
13010         PickReference "", "Front", True
13011         Set feature = TryMate("pin-ball-2", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
13012         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13014     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-2 (see the option lines of the log)"
13015     Remember "3", feature
End Sub

Private Sub Build123()

End Sub

Private Sub Build124()

End Sub

Private Sub Build125()

End Sub

Private Sub Build126()

End Sub

Private Sub Build127()

End Sub

Private Sub Build128()

End Sub

Private Sub Build129()

End Sub

Private Sub Build130()

End Sub

Private Sub Build131()

End Sub

Private Sub Build132()

End Sub

Private Sub Build133()

End Sub

Private Sub Build134()
    Dim feature As Object
    Dim transform As Variant
13065     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13068     doc.ClearSelection2 True
13069     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13070     Set feature = InsertComponent("P01a", "block", transform, True)
13071     Remember "0", feature
13072     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13075     doc.ClearSelection2 True
13076     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13077     Set feature = InsertComponent("P16a", "pin", transform, False)
13078     Remember "1", feature
13079     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13082     doc.ClearSelection2 True
13083     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13084     Set feature = InsertComponent("P02a", "ring", transform, True)
13085     Remember "2", feature
13086     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13089     doc.ClearSelection2 True
13090     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13092     doc.ClearSelection2 True
13093     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13094     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13095     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13096     Remember "3", feature
End Sub

Private Sub Build135()
    Dim feature As Object
    Dim transform As Variant
13102     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13105     doc.ClearSelection2 True
13106     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13107     Set feature = InsertComponent("P01a", "block", transform, True)
13108     Remember "0", feature
13109     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13112     doc.ClearSelection2 True
13113     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13114     Set feature = InsertComponent("P16a", "pin", transform, False)
13115     Remember "1", feature
13116     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13119     doc.ClearSelection2 True
13120     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13121     Set feature = InsertComponent("P02a", "ring", transform, True)
13122     Remember "2", feature
13123     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13126     doc.ClearSelection2 True
13127     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13129     doc.ClearSelection2 True
13130     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13131     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13132     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13133     Remember "3", feature
13134     apiInputs = "op=4 inputs(mm)={""component"": ""pin"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
13135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13137     doc.ClearSelection2 True
13138     Set feature = components("pin")
    stepLabel = currentIdentity & ": SetSuppression2"
13140     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
13141     Remember "4", feature
End Sub

Private Sub Build136()
    Dim feature As Object
    Dim transform As Variant
13147     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13150     doc.ClearSelection2 True
13151     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13152     Set feature = InsertComponent("P01a", "block", transform, True)
13153     Remember "0", feature
13154     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13157     doc.ClearSelection2 True
13158     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13159     Set feature = InsertComponent("P16a", "pin", transform, False)
13160     Remember "1", feature
13161     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13164     doc.ClearSelection2 True
13165     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13166     Set feature = InsertComponent("P02a", "ring", transform, True)
13167     Remember "2", feature
13168     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13171     doc.ClearSelection2 True
13172     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13174     doc.ClearSelection2 True
13175     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13176     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13177     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13178     Remember "3", feature
13179     apiInputs = "op=4 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
13180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13182     doc.ClearSelection2 True
13183     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
13185     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
13186     Remember "4", feature
End Sub

Private Sub Build137()
    Dim feature As Object
    Dim transform As Variant
13192     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13195     doc.ClearSelection2 True
13196     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13197     Set feature = InsertComponent("P01a", "block", transform, True)
13198     Remember "0", feature
13199     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13202     doc.ClearSelection2 True
13203     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13204     Set feature = InsertComponent("P16a", "pin", transform, False)
13205     Remember "1", feature
13206     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13209     doc.ClearSelection2 True
13210     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13211     Set feature = InsertComponent("P02a", "ring", transform, True)
13212     Remember "2", feature
13213     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13216     doc.ClearSelection2 True
13217     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13219     doc.ClearSelection2 True
13220     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13221     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13222     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13223     RememberMate "pin_top"
13224     Remember "3", feature
13225     apiInputs = "op=4 inputs(mm)={""kind"": ""assembly"", ""mate"": ""pin_top"", ""suppressed"": true, ""type"": ""assembly""}"
13226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13228     doc.ClearSelection2 True
13229     SuppressMate "pin_top"
13230     Set feature = mateFeatures("pin_top")
13231     Remember "4", feature
End Sub

Private Sub Build138()

End Sub

Private Sub Build139()

End Sub

Private Sub Build140()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13246     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13249     doc.ClearSelection2 True
13250     StartSketch "XZ", Nothing, 0.0#
13251     p = LocalPoint(0.0#, 0.0#, 0.0#)
13252     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13253     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13255     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13256     EndEntity
13257     Require segment, "Sketch entity creation failed"
13258     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13260     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13262     doc.SketchManager.InsertSketch True
13263     Set feature = NewestFeature()
13264     Remember "axis_circle", feature
13265     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13268     doc.ClearSelection2 True
13269     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13270     Remember "curve", feature
13271     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13274     doc.ClearSelection2 True
13275     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13276     Remember "profile_plane", feature
13277     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13280     doc.ClearSelection2 True
13281     StartSketchOnFeature Ref("profile_plane")
13282     VerifyProfilePlane
13283     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13284     ProfileCentre p
13285     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13286     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13288     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13289     EndEntity
13290     Require segment, "Sketch entity creation failed"
13291     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13292     PierceCircle segment, Ref("curve")
13293     profileCircleRadius = 0.001#
13294     DiagCircleCentre segment
13295     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13297     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13299     doc.SketchManager.InsertSketch True
13300     Set feature = NewestFeature()
13301     Remember "profile", feature
13302     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13305     doc.ClearSelection2 True
13306     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13307     Remember "4", feature
End Sub

Private Sub Build141()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13314     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13317     doc.ClearSelection2 True
13318     StartSketch "XZ", Nothing, 0.0#
13319     p = LocalPoint(0.0#, 0.0#, 0.0#)
13320     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13321     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13323     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13324     EndEntity
13325     Require segment, "Sketch entity creation failed"
13326     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13328     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13330     doc.SketchManager.InsertSketch True
13331     Set feature = NewestFeature()
13332     Remember "axis_circle", feature
13333     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13336     doc.ClearSelection2 True
13337     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13338     Remember "curve", feature
13339     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13342     doc.ClearSelection2 True
13343     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13344     Remember "profile_plane", feature
13345     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13348     doc.ClearSelection2 True
13349     StartSketchOnFeature Ref("profile_plane")
13350     VerifyProfilePlane
13351     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13352     ProfileCentre p
13353     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13354     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13356     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13357     EndEntity
13358     Require segment, "Sketch entity creation failed"
13359     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13360     PierceCircle segment, Ref("curve")
13361     profileCircleRadius = 0.001#
13362     DiagCircleCentre segment
13363     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13365     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13367     doc.SketchManager.InsertSketch True
13368     Set feature = NewestFeature()
13369     Remember "profile", feature
13370     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13373     doc.ClearSelection2 True
13374     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13375     Remember "4", feature
End Sub

Private Sub Build142()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13382     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13385     doc.ClearSelection2 True
13386     StartSketch "XZ", Nothing, 0.0#
13387     p = LocalPoint(0.0#, 0.0#, 0.0#)
13388     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13389     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13391     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13392     EndEntity
13393     Require segment, "Sketch entity creation failed"
13394     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13398     doc.SketchManager.InsertSketch True
13399     Set feature = NewestFeature()
13400     Remember "axis_circle", feature
13401     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13404     doc.ClearSelection2 True
13405     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13406     Remember "curve", feature
13407     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13410     doc.ClearSelection2 True
13411     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13412     Remember "profile_plane", feature
13413     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13416     doc.ClearSelection2 True
13417     StartSketchOnFeature Ref("profile_plane")
13418     VerifyProfilePlane
13419     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13420     ProfileCentre p
13421     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13422     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13424     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13425     EndEntity
13426     Require segment, "Sketch entity creation failed"
13427     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13428     PierceCircle segment, Ref("curve")
13429     profileCircleRadius = 0.001#
13430     DiagCircleCentre segment
13431     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13433     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13435     doc.SketchManager.InsertSketch True
13436     Set feature = NewestFeature()
13437     Remember "profile", feature
13438     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13441     doc.ClearSelection2 True
13442     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13443     Remember "4", feature
End Sub

Private Sub Build143()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13450     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13453     doc.ClearSelection2 True
13454     StartSketch "XZ", Nothing, 0.0#
13455     p = LocalPoint(0.0#, 0.0#, 0.0#)
13456     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13457     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13459     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13460     EndEntity
13461     Require segment, "Sketch entity creation failed"
13462     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13464     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13466     doc.SketchManager.InsertSketch True
13467     Set feature = NewestFeature()
13468     Remember "axis_circle", feature
13469     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13472     doc.ClearSelection2 True
13473     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13474     Remember "curve", feature
13475     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13478     doc.ClearSelection2 True
13479     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13480     Remember "profile_plane", feature
13481     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13482     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13484     doc.ClearSelection2 True
13485     StartSketchOnFeature Ref("profile_plane")
13486     VerifyProfilePlane
13487     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13488     ProfileCentre p
13489     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13490     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13492     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13493     EndEntity
13494     Require segment, "Sketch entity creation failed"
13495     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13496     PierceCircle segment, Ref("curve")
13497     profileCircleRadius = 0.001#
13498     DiagCircleCentre segment
13499     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13501     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13503     doc.SketchManager.InsertSketch True
13504     Set feature = NewestFeature()
13505     Remember "profile", feature
13506     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13509     doc.ClearSelection2 True
13510     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13511     Remember "4", feature
End Sub

Private Sub Build144()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13518     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13521     doc.ClearSelection2 True
13522     StartSketch "XZ", Nothing, 0.0#
13523     p = LocalPoint(0.0#, 0.0#, 0.0#)
13524     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13525     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13527     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13528     EndEntity
13529     Require segment, "Sketch entity creation failed"
13530     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13532     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13534     doc.SketchManager.InsertSketch True
13535     Set feature = NewestFeature()
13536     Remember "axis_circle", feature
13537     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13540     doc.ClearSelection2 True
13541     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13542     Remember "curve", feature
13543     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13546     doc.ClearSelection2 True
13547     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13548     Remember "profile_plane", feature
13549     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13552     doc.ClearSelection2 True
13553     StartSketchOnFeature Ref("profile_plane")
13554     VerifyProfilePlane
13555     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13556     ProfileCentre p
13557     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13558     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13560     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13561     EndEntity
13562     Require segment, "Sketch entity creation failed"
13563     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13564     PierceCircle segment, Ref("curve")
13565     profileCircleRadius = 0.001#
13566     DiagCircleCentre segment
13567     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13569     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13571     doc.SketchManager.InsertSketch True
13572     Set feature = NewestFeature()
13573     Remember "profile", feature
13574     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13575     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13577     doc.ClearSelection2 True
13578     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13579     Remember "4", feature
End Sub

Private Sub Build145()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13586     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13589     doc.ClearSelection2 True
13590     StartSketch "XZ", Nothing, 0.0#
13591     p = LocalPoint(0.0#, 0.0#, 0.0#)
13592     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13593     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13595     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13596     EndEntity
13597     Require segment, "Sketch entity creation failed"
13598     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13602     doc.SketchManager.InsertSketch True
13603     Set feature = NewestFeature()
13604     Remember "axis_circle", feature
13605     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13608     doc.ClearSelection2 True
13609     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
13610     Remember "curve", feature
13611     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13614     doc.ClearSelection2 True
13615     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13616     Remember "profile_plane", feature
13617     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13620     doc.ClearSelection2 True
13621     StartSketchOnFeature Ref("profile_plane")
13622     VerifyProfilePlane
13623     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13624     ProfileCentre p
13625     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13626     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13628     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13629     EndEntity
13630     Require segment, "Sketch entity creation failed"
13631     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13632     PierceCircle segment, Ref("curve")
13633     profileCircleRadius = 0.001#
13634     DiagCircleCentre segment
13635     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13637     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13639     doc.SketchManager.InsertSketch True
13640     Set feature = NewestFeature()
13641     Remember "profile", feature
13642     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13645     doc.ClearSelection2 True
13646     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13647     Remember "4", feature
End Sub

Private Sub Build146()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13654     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13657     doc.ClearSelection2 True
13658     StartSketch "XZ", Nothing, 0.0#
13659     p = LocalPoint(0.0#, 0.0#, 0.0#)
13660     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13661     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13663     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13664     EndEntity
13665     Require segment, "Sketch entity creation failed"
13666     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13670     doc.SketchManager.InsertSketch True
13671     Set feature = NewestFeature()
13672     Remember "axis_circle", feature
13673     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
13674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13676     doc.ClearSelection2 True
13677     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13678     Remember "curve", feature
13679     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13682     doc.ClearSelection2 True
13683     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13684     Remember "profile_plane", feature
13685     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13688     doc.ClearSelection2 True
13689     StartSketchOnFeature Ref("profile_plane")
13690     VerifyProfilePlane
13691     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13692     ProfileCentre p
13693     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13694     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13696     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13697     EndEntity
13698     Require segment, "Sketch entity creation failed"
13699     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13700     PierceCircle segment, Ref("curve")
13701     profileCircleRadius = 0.001#
13702     DiagCircleCentre segment
13703     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13705     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13707     doc.SketchManager.InsertSketch True
13708     Set feature = NewestFeature()
13709     Remember "profile", feature
13710     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13713     doc.ClearSelection2 True
13714     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13715     Remember "4", feature
End Sub

Private Sub Build147()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13722     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13725     doc.ClearSelection2 True
13726     StartSketch "XZ", Nothing, 0.0#
13727     p = LocalPoint(0.0#, 0.0#, 0.0#)
13728     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13729     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13731     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13732     EndEntity
13733     Require segment, "Sketch entity creation failed"
13734     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13736     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13738     doc.SketchManager.InsertSketch True
13739     Set feature = NewestFeature()
13740     Remember "axis_circle", feature
13741     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13744     doc.ClearSelection2 True
13745     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
13746     Remember "curve", feature
13747     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13750     doc.ClearSelection2 True
13751     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13752     Remember "profile_plane", feature
13753     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13756     doc.ClearSelection2 True
13757     StartSketchOnFeature Ref("profile_plane")
13758     VerifyProfilePlane
13759     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13760     ProfileCentre p
13761     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13762     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13764     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13765     EndEntity
13766     Require segment, "Sketch entity creation failed"
13767     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13768     PierceCircle segment, Ref("curve")
13769     profileCircleRadius = 0.001#
13770     DiagCircleCentre segment
13771     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13773     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13775     doc.SketchManager.InsertSketch True
13776     Set feature = NewestFeature()
13777     Remember "profile", feature
13778     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13781     doc.ClearSelection2 True
13782     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13783     Remember "4", feature
End Sub

Private Sub Build148()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
13792     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13795     doc.ClearSelection2 True
13796     StartSketch "XZ", Nothing, 0.0#
13797     p = LocalPoint(0.0#, 0.0#, 0.0#)
13798     q = LocalPoint(0.04#, 0.0#, 0.0#)
13799     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13800     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13802     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13803     EndEntity
13804     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13806     segment.ConstructionGeometry = False
13807     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13808     p = LocalPoint(0.04#, 0.0#, 0.0#)
13809     q = LocalPoint(0.04#, 0.0#, 0.005#)
13810     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13811     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13813     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13814     EndEntity
13815     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13817     segment.ConstructionGeometry = False
13818     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13819     p = LocalPoint(0.04#, 0.0#, 0.005#)
13820     q = LocalPoint(0.005#, 0.0#, 0.005#)
13821     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13822     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13824     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13825     EndEntity
13826     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13828     segment.ConstructionGeometry = False
13829     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13830     p = LocalPoint(0.005#, 0.0#, 0.005#)
13831     q = LocalPoint(0.005#, 0.0#, 0.03#)
13832     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13833     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13835     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13836     EndEntity
13837     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13839     segment.ConstructionGeometry = False
13840     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13841     p = LocalPoint(0.005#, 0.0#, 0.03#)
13842     q = LocalPoint(0.0#, 0.0#, 0.03#)
13843     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13844     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13846     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13847     EndEntity
13848     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13850     segment.ConstructionGeometry = False
13851     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13852     p = LocalPoint(0.0#, 0.0#, 0.03#)
13853     q = LocalPoint(0.0#, 0.0#, 0.0#)
13854     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13855     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13857     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13858     EndEntity
13859     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13861     segment.ConstructionGeometry = False
13862     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13864     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13866     doc.SketchManager.InsertSketch True
13867     Set feature = NewestFeature()
13868     Remember "0", feature
13869     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
13870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13872     doc.ClearSelection2 True
13873     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
13875     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
13877     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
13878     Remember "1", feature
13879     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
13880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13882     doc.ClearSelection2 True
13883     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
13884     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
13886     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
13887     Remember "2", feature
End Sub

Private Sub Build149()
    Dim feature As Object
13892     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
13893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13895     doc.ClearSelection2 True
13896     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
13897     Set feature = doc
13898     Remember "0", feature
End Sub
