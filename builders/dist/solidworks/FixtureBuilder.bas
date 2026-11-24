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
    ' The component an answer-key path ("mid/pair/block") names: the top-level label, then each subassembly's localName instance name
    ' found among IComponent2.GetChildren.
    Dim labels As Variant, i As Long, component As Object, file As String, localName As String, children As Variant, child As Variant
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
1599         localName = localNames(file & "|" & CStr(labels(i)))
1600         matches = 0
    stepLabel = currentIdentity & ": GetChildren"
1602         children = component.GetChildren()
1603         If IsArray(children) Then
1604             For Each child In children
    stepLabel = currentIdentity & ": Name2"
1606                 suffix = CStr(child.Name2)
1607                 If InStrRev(suffix, "/") > 0 Then suffix = Mid$(suffix, InStrRev(suffix, "/") + 1)
1608                 If suffix = localName Then
1609                     matches = matches + 1
1610                     Set found = child
                End If
            Next child
        End If
    stepLabel = currentIdentity & ": Name2"
1615         If matches <> 1 Then Err.Raise 5, , CStr(matches) & " children of " & CStr(component.Name2) & " are named " & localName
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

Private Sub RefreshComponents()
    ' A component object fetched before the rebuild may be stale: fetch every top-level one again by its instance name.
    Dim keys As Variant, key As Variant, fresh As Object
    stepLabel = currentIdentity & ": Keys"
1659     keys = components.Keys
1660     For Each key In keys
    stepLabel = currentIdentity & ": GetComponentByName"
1662         Set fresh = AssemblyDocument(doc).GetComponentByName(CStr(components(key).Name2))
1663         If Not fresh Is Nothing Then Set components(key) = fresh
    Next key
End Sub

Private Sub FinishPlacements()
1668     If placementChecked + placementSkipped = 0 And Len(placementProblems) = 0 Then Exit Sub
1669     If Len(placementProblems) = 0 Then
1670         placementReport = "pass (" & CStr(placementChecked) & " instances read back, " & CStr(placementSkipped) & " suppressed not read)"
    Else
1672         placementReport = "fail (" & CStr(UBound(Split(placementProblems, "; ")) + 1) & " of " & CStr(placementChecked) & "): " & placementProblems
    End If
1674     AppendLog currentFolder, currentIdentity, "placement check", 0, 0, placementReport
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1679     Set assemblyDoc = doc
1680     On Error GoTo Failed
1681     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1683     Set doc = component.GetModelDoc2()
1684     Require doc, "Component model is not loaded"
1685     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1686     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1688     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1689     Require ComponentGeom, "Component entity mapping failed"
1690     Exit Function
Failed:
1692     message = "(line " & CStr(Erl) & "): " & Err.Description
1693     Set doc = assemblyDoc
1694     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1702     If Left$(probeCandidate, 4) <> "face" Then
1703         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1704         Exit Function
    End If
1706     Set assemblyDoc = doc
1707     On Error GoTo Failed
1708     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1710     Set doc = component.GetModelDoc2()
1711     Require doc, "Component model is not loaded"
1712     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1713     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1715     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1717     faces = edge.GetTwoAdjacentFaces2()
1718     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1719     For i = LBound(faces) To UBound(faces)
1720         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1722         normal = face.Normal
1723         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1725         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1726             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1727             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1729                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1730                 Exit For
            End If
        End If
    Next i
1734     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1735     Exit Function
Failed:
1737     message = "(line " & CStr(Erl) & "): " & Err.Description
1738     Set doc = assemblyDoc
1739     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1744     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1748     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1754     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1755     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1759         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1761         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1762         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1763         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1764         upper = 0#
1765         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1767         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1768         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1771     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1772     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1782     callInputs = "cylindrical face point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    stepLabel = currentIdentity & ": GetBodies2"
1784     bodies = PartDocument(doc).GetBodies2(0, False)
1785     If Not IsEmpty(bodies) Then
1786         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1788             entities = body.GetFaces()
1789             If Not IsEmpty(entities) Then
1790                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1792                     closeFlag = entity.GetClosestPointOn(x, y, z)
1793                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1795                         Set surface = entity.GetSurface()
1796                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1798                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1800                                 params = surface.CylinderParams
1801                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1802                                 If length > 0 Then
1803                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1804                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1805                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1806                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1807                                     If size > 0.000000001 Then
1808                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1809                                             count = count + 1
1810                                             Set CylinderFace = entity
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
1821     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1826     Set assemblyDoc = doc
1827     On Error GoTo Failed
1828     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1830     Set doc = component.GetModelDoc2()
1831     Require doc, "Component model is not loaded"
1832     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1833     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1835     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1836     Require ComponentCylinderGeom, "Component entity mapping failed"
1837     Exit Function
Failed:
1839     message = "(line " & CStr(Erl) & "): " & Err.Description
1840     Set doc = assemblyDoc
1841     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1850     box = component.GetBox(False, False)
1851     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1852     If nx <> 0 Then
1853         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1855         index = 1: sign = ny: plane = py
    Else
1857         index = 2: sign = nz: plane = pz
    End If
1859     a = sign * (box(index) - plane)
1860     b = sign * (box(index + 3) - plane)
1861     low = a: high = b
1862     If b < a Then
1863         low = b: high = a
    End If
1865     centre = (low + high) / 2
1866     If wantOutside Then
1867         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1869         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1871     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1878     Set surface = entity.GetSurface()
1879     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1881     params = surface.CylinderParams
1882     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1883     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1888     For Each item In values
1889         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1895     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1897     For Each key In components.Keys
1898         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1900         map(CStr(key)) = CStr(component.Name2)
    Next key
1902     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1913     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1914         RecordMitigation "showconfiguration-already-active", False, True
1915         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1918     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1920     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1921     If nowActive = configName Then
1922         If Not shown Then
1923             RecordMitigation "showconfiguration-false-but-active", True, True
1924             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1926         Exit Sub
    End If
1928     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1937     Set configManager = doc.ConfigurationManager
1938     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1940     existing = doc.GetConfigurationNames()
1941     If Not IsEmpty(existing) Then
1942         For Each item In existing
1943             If Len(names) > 0 Then names = names & ", "
1944             names = names & CStr(item)
1945             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1949     Set config = configManager.ActiveConfiguration
1950     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1952     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1955     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1956     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1958     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1960     If config.Name <> configName Then
1961         RecordMitigation "configuration-activate-after-add", True, True
1962         ActivateConfiguration doc, configName, "the new configuration"
1963         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1965     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1968         instance = CStr(components(CStr(item)).Name2)
1969         statuses = ""
1970         For attempt = 0 To 1
1971             If attempt = 1 Then
1972                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1974                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1977             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1979             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1980             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1981             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1983             status = component.SetSuppression2(0)
1984             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1985             If status = swSuppressionChangeOk Then
1986                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1987                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1988                 Exit For
            End If
        Next attempt
1991         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1993     wanted = master
1994     If requestedActive <> "master" Then wanted = configName
1995     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1997     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1999     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
2000     Set entry = CreateObject("Scripting.Dictionary")
2001     entry("kind") = "configuration"
2002     entry("master") = master
2003     entry("name") = configName
2004     entry("active") = wanted
2005     entry("targets") = targets
2006     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
2008     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2016     Set configManager = doc.ConfigurationManager
2017     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
2019     Set config = configManager.ActiveConfiguration
2020     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
2022     states = config.GetDisplayStates()
2023     If Not IsEmpty(states) Then
2024         For Each item In states
2025             If Len(names) > 0 Then names = names & ", "
2026             names = names & CStr(item)
2027             defaultState = CStr(item)
2028             count = count + 1
        Next item
    End If
2031     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
2032     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
2034     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
2036     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
2037     For Each item In targets
2038         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
2040         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
2042         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
2044             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
2046             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
2048             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
2049             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
2052     wanted = defaultState
2053     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
2055     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
2056     Set entry = CreateObject("Scripting.Dictionary")
2057     entry("kind") = "display_state"
2058     entry("default") = defaultState
2059     entry("name") = stateName
2060     entry("active") = wanted
2061     entry("targets") = targets
2062     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
2064     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
2069     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
2071     everyComponent = AssemblyDocument(model).GetComponents(True)
2072     If Not IsEmpty(everyComponent) Then
2073         For Each item In everyComponent
2074             Set component = item
    stepLabel = currentIdentity & ": Name2"
2076             Set parts(CStr(component.Name2)) = component
        Next item
    End If
2079     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
2087     existing = model.GetConfigurationNames()
2088     For Each item In existing
2089         If Len(names) > 0 Then names = names & ", "
2090         names = names & CStr(item)
2091         count = count + 1
2092         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
2094     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
2096     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
2098     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
2100     active = config.Name
2101     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
2102     Set instanceMap = entry("components")
2103     For Each item In existing
2104         ActivateConfiguration model, CStr(item), "saved configuration"
2105         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
2107         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
2109             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
2110             Set component = parts(CStr(instanceMap(label)))
2111             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
2113             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
2116     ActivateConfiguration model, active, "saved configuration (reactivating)"
2117     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
2122     Set parts = SavedComponents(model)
2123     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
2125     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
2127         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
2128         Set component = parts(CStr(instanceMap(label)))
2129         expected = swComponentVisible
2130         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
2132         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2140     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
2142     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
2144     states = config.GetDisplayStates()
2145     For Each item In states
2146         If Len(names) > 0 Then names = names & ", "
2147         names = names & CStr(item)
2148         count = count + 1
2149         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
2151     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
2153     CheckVisibility model, entry, CStr(entry("active"))
2154     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
2156         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
2157         CheckVisibility model, entry, CStr(item)
    Next item
2159     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
2166     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
2167     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
2168     Require model, "The saved assembly could not be reopened to read its states back"
2169     On Error GoTo Failed
2170     For Each entry In stateChecks
2171         If Len(report) > 0 Then report = report & "; "
2172         If CStr(entry("kind")) = "configuration" Then
2173             report = report & ReadBackConfiguration(model, entry)
        Else
2175             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
2179     app.CloseDoc model.GetTitle()
2180     CheckSavedStates = "saved file read back: " & report
2181     Exit Function
Failed:
2183     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
2185     app.CloseDoc model.GetTitle()
2186     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
2191     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
2193     Set feature = doc.FirstFeature()
2194     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2196         If feature.GetTypeName2() = "RefPlane" Then
2197             If count = wanted Then Exit Do
2198             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2201         Set feature = feature.GetNextFeature()
    Loop
2203     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
2205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2207     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
2208     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
2210         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
2211         Require feature, "Reference plane failed"
2212         Set feature = NewestFeature()
    End If
2214     Require feature, "Reference plane failed"
2215     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
2223     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2225     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
2226     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2228     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
2230     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
2232     doc.ClearSelection2 True
2233     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
2235     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
2236     Set WorldAxis = NewestFeature()
2237     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
2243     Set vertex = edge.GetStartVertex()
2244     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
2246     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
2248     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
2249     For i = 0 To 1
2250         Set vertex = vertices(i)
2251         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
2253         point = vertex.GetPoint()
2254         If PointDistance(point, startPoint) <= 0.0000001 Then
2255             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
2257             radii(i) = endRadius
        Else
2259             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
2262     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
2263     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
2267     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
2273     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
2274     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
2276     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
2281     ReDim result(LBound(values) To UBound(values))
2282     For i = LBound(values) To UBound(values)
2283         result(i) = CDbl(values(i))
    Next i
2285     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
2290     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
2292     Set point = app.GetMathUtility().CreatePoint(coordinates)
2293     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2295     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
2297     Set point = point.MultiplyTransform(sketchTransform)
2298     Require point, "Math point transform failed"
    ' Revisions 34.4.0 and 31.5.0 (SolidWorks 2023) both returned (0,0,0) off the XY plane.
    ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
2302     values = point.ArrayData
2303     RecordMitigation "arraydata-copy-always"
2304     If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
2305         LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
    Else
2307         LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2318     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2319     matrix = TransformValues(sketchTransform)
2320     If Not MatrixUsable(matrix) Then Exit Function
2321     localValues = MatrixPoint(matrix, x, y, z)
    ' All three coordinates: cvl's revision 31.5.0 W01f centre was off the profile plane (sketch z -7.9e-4 m).
2323     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2 + (localValues(2) - CDbl(values(2))) ^ 2) <= 0.000000001 Then Exit Function
2324     RecordMitigation "localpoint-arraydata-mismatch"
2325     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2328     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2337     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2338     If planar Then
2339         mapped = PlaneMap(x, y, z)
2340         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2341             RecoverLocalPoint = mapped
2342             Exit Function
        End If
    End If
2345     RecordMitigation "localpoint-zero-detected"
2346     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2347     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2348     If Not matrixLogged Then
2349         If IsArray(matrix) Then
2350             note = note & " matrix=" & NumberList(matrix)
        Else
2352             note = note & " matrix=unavailable"
        End If
2354         matrixLogged = True
    End If
2356     If MatrixUsable(matrix) Then
2357         localValues = MatrixPoint(matrix, x, y, z)
2358         If planar Then
2359             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2360                 RecordMitigation "localpoint-matrix-mismatch"
2361                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2362                 localValues = Empty
            End If
        End If
2365         If IsArray(localValues) Then
2366             RecordMitigation "localpoint-matrix"
2367             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2368             RecoverLocalPoint = localValues
2369             Exit Function
        End If
    End If
2372     If planar Then
2373         RecordMitigation "localpoint-planemap"
2374         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2375         RecoverLocalPoint = mapped
2376         Exit Function
    End If
2378     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2379     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2385     On Error GoTo Failed
2386     TransformValues = sketchTransform.ArrayData
2387     Exit Function
Failed:
2389     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2395     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2405     If Not IsArray(matrix) Then Exit Function
2406     first = LBound(matrix)
2407     If UBound(matrix) - first < 12 Then Exit Function
2408     For i = 0 To 12
2409         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2411     For i = 0 To 2
2412         For j = 0 To 2
2413             dot = 0#
2414             For k = 0 To 2
2415                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2417             expected = 0#
2418             If i = j Then expected = 1#
2419             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2422     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2428     first = LBound(matrix)
2429     scaleFactor = CDbl(matrix(first + 12))
2430     For j = 0 To 2
2431         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2433     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2438     For i = LBound(values) To UBound(values)
2439         If i > LBound(values) Then text = text & ","
2440         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2442     NumberList = text
End Function

Private Sub BeginEntity()
2446     oldAddToDB = doc.SketchManager.AddToDB
2447     entityModeSaved = True
2448     doc.SketchManager.AddToDB = True
2449     RecordMitigation "addtodb-always"
2450     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2454     If Not entityModeSaved Then Exit Sub
2455     doc.SketchManager.AddToDB = oldAddToDB
2456     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2462     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2464     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2466     Set display = doc.AddDimension2(x, y, z)
2467     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2469     Set value = display.GetDimension2(0)
2470     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2472     value.SystemValue = size
2473     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2480     Set equations = doc.GetEquationMgr()
2481     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2483     index = equations.Add2(equations.GetCount(), text, True)
2484     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2490     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2492     text = """" & target.FullName & """ = " & rightSide
2493     AddEquation text
2494     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2495     Set drivenDimensions(drivenCount) = target
2496     drivenExpected(drivenCount) = expected
2497     drivenLabels(drivenCount) = label & ": " & text
2498     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2503     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2505         measured = drivenDimensions(i).SystemValue
2506         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2514     Set feature = doc.FeatureByPositionReverse(0)
2515     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2517         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2519     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2525     Set feature = doc.FirstFeature()
2526     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2528         If feature.GetTypeName2() = wanted Then
2529             Set FindFeature = feature
2530             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2533         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2539     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2540     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
2547     On Error Resume Next
    stepLabel = currentIdentity & ": CreateMassProperty2" & " " & apiInputs & " " & callInputs
2549     Set massProperty = doc.Extension.CreateMassProperty2()
2550     If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": UseSystemUnits"
2552     massProperty.UseSystemUnits = True
2553     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": AccuracyLevel"
2555     massProperty.AccuracyLevel = 2
2556     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": IncludeHiddenBodiesOrComponents"
2558     massProperty.IncludeHiddenBodiesOrComponents = True
2559     Err.Clear
    stepLabel = currentIdentity & ": Recalculate"
2561     massProperty.Recalculate
2562     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": Volume"
2564     value = CDbl(massProperty.Volume) * 1000000000#
2565     If Err.Number <> 0 Then GoTo Finish
2566     If value > 0 Then AccurateVolume = value
Finish:
2568     If Err.Number <> 0 Then failure = CleanError(Err.Description)
2569     Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
2575     bodies = SolidBodies()
2576     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2578         properties = body.GetMassProperties(1#)
2579         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2581     volumeBodySum = total * 1000000000#
2582     accurate = AccurateVolume(failure)
2583     volumeFailure = failure
2584     If accurate > 0 Then
2585         volumeRoute = "IMassProperty2.AccuracyLevel=2"
2586         MeasuredVolume = accurate
    Else
2588         volumeRoute = "body-sum"
2589         MeasuredVolume = volumeBodySum
    End If
2591     volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2597     bodies = SolidBodies()
2598     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2600         properties = body.GetMassProperties(1#)
2601         total = total + CDbl(properties(LBound(properties) + 3))
2602         For i = 0 To 2
2603             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2606     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2607     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2614     direction(axisIndex) = side
2615     bodies = SolidBodies()
2616     first = True
2617     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2619         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2620         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2625         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2626         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2632     measured = MeasuredVolume()
2633     tolerance = 0.0001 * Abs(expected)
2634     If tolerance < 0.05 Then tolerance = 0.05
2635     AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
2636     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2637     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2642     measured = MeasuredExtreme(axisIndex, side)
2643     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2644     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2645     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2650     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2651     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2652     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
    Dim flangeFeature As Object, flangeData As Object
2658     Set feature = FindFeature("SheetMetal")
2659     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2661     Set sheetData = feature.GetDefinition()
2662     Require sheetData, "Sheet-Metal feature data unavailable"
    ' S02j: an Edge-Flange with its own bend radius / bend allowance is what the portal reads, so it is what is checked.
2664     Set flangeFeature = FindFeature("EdgeFlange")
    stepLabel = currentIdentity & ": GetDefinition"
2666     If Not flangeFeature Is Nothing Then Set flangeData = flangeFeature.GetDefinition()
2667     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius"
    stepLabel = currentIdentity & ": BendRadius"
2671             measured = sheetData.BendRadius * 1000#
2672             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2674                 If Not flangeData.UseDefaultBendRadius Then measured = flangeData.BendRadius * 1000#
            End If
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2678             Set allowance = sheetData.GetCustomBendAllowance()
2679             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2681                 If Not flangeData.UseDefaultBendAllowance Then Set allowance = flangeData.GetCustomBendAllowance()
            End If
2683             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2685             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2687             measured = allowance.KFactor
    End Select
2689     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2690     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2694     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2695     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2701     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2703         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2704         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2706         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2708         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2713     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2714     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2724     baseRoute = ""
2725     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2726     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2727     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2729     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2730     If Not feature Is Nothing Then
2731         baseRoute = "insert"
2732         Set BaseFlangeFeature = feature
2733         Exit Function
    End If
2735     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2739     RecordMitigation "baseflange-doc-example", True, True
2740     PrepareBaseFlange profileFeature, kFactor, False
2741     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2743     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2744     If Not feature Is Nothing Then
2745         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2747         Set sheet = FindFeature("SheetMetal")
2748         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2750         Set sheetData = sheet.GetDefinition()
2751         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2753         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2755         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2757         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2759         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2761         sheetData.ReleaseSelectionAccess
2762         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2763         baseRoute = "insert"
2764         Set BaseFlangeFeature = feature
2765         Exit Function
    End If
2767     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2769     RecordMitigation "baseflange-featuredata", True, True
2770     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2771     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2773     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2774     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2776     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2778     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2781     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2783         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2785         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2788         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2791     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2793     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2795     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2797     Set feature = doc.FeatureManager.CreateFeature(baseData)
2798     If Not feature Is Nothing Then
2799         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2800         baseRoute = "featuredata"
2801         Set BaseFlangeFeature = feature
2802         Exit Function
    End If
2804     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2805     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2811     Set flange = FindFeature("SMBaseFlange")
2812     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2814     Set baseFlangeData = flange.GetDefinition()
2815     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2817     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2818     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2820         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2822         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2825         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2827         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2830     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2832     baseFlangeData.ReleaseSelectionAccess
2833     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2834     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2839     near = MeasuredExtreme(axisIndex, -side)
2840     far = MeasuredExtreme(axisIndex, side)
2841     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2842         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2844         BaseFlangeSide = "wrong"
    Else
2846         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2851     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2856     doc.EditUndo2 1
2857     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2866     Set profileFeature = lastFeature
2867     Require profileFeature, "Base flange profileFeature sketch missing"
2868     origin = planeOffset * 1000#
2869     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2871     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2872     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2873     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2874     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2876         RecordMitigation "baseflange-thicken-reverse", True, True
2877         BaseFlangeUndo
2878         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2879         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2880         If verdict = "ok" Then
2881             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2883             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2886             RecordMitigation "baseflange-reverse-direction", True, True
2887             BaseFlangeUndo
2888             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2889             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2890             If verdict = "ok" Then
2891                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2893                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2896                 RecordMitigation "baseflange-modify-reverse", True, True
2897                 BaseFlangeUndo
2898                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2899                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2900                 For Each member In Array("ReverseThickness", "ReverseDirection")
2901                     If verdict = "ok" Then Exit For
2902                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2903                     FlipBuiltBaseFlange CStr(member), tried
2904                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2905                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2906                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2907                         FlipBuiltBaseFlange CStr(member), tried
2908                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2911                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2912                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2916     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2917     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2926     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2928     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2929     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2931     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2933     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2935     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2937     Set profileSketch = doc.SketchManager.ActiveSketch
2938     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2940     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2941     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2942     If IsArray(spanStart) Then
2943         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2944         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2945         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2949         doc.ClearSelection2 True
2950         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2952         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2954         segments = profileSketch.GetSketchSegments()
2955         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2956         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2958         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2960         Set endPoint = profileLine.GetEndPoint2()
2961         Require startPoint, "Converted flange edge has no start point"
2962         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2964         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2966         pb = Array(endPoint.X, endPoint.Y, 0#)
2967         count = 4
    End If
2969     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2970     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2971     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2972     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2973     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2974     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2975     For i = 0 To count - 2
2976         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2977         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2979         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2980         EndEntity
2981         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2984     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2986     doc.SketchManager.InsertSketch True
2987     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal kFactor As Double) As Object
2991     Set flangeEdges(0) = edge
2992     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2993     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#, kFactor)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object, flangeAllowance As Object
3001     ReDim edges(count - 1)
3002     ReDim sketches(count - 1)
3003     For i = 0 To count - 1
3004         Set edges(i) = flangeEdges(i)
3005         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3008     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
3009     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
3010     edgeList = edges
3011     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
3013     result = flangeData.AddEdges(edgeList, sketchList)
3014     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
3016     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
3018     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
3020     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
3022     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
3024     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
3026     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3028     flangeData.UseDefaultBendAllowance = (kFactor <= 0#)
3029     If kFactor > 0# Then
        ' S02j: the flange's own K-factor (ICustomBendAllowance, SetCustomBendAllowance: both in the 25.5.0 interop, SolidWorks 2017+).
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
3032         Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
3033         Require flangeAllowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
3035         flangeAllowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
3037         flangeAllowance.KFactor = kFactor
    stepLabel = currentIdentity & ": SetCustomBendAllowance"
3039         flangeData.SetCustomBendAllowance flangeAllowance
    End If
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3042     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
3044     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
3046     flangeData.UseDefaultBendRelief = (reliefMode = 0)
3047     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
3049         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
3051         flangeData.UseReliefRatio = (reliefMode = 1)
3052         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
3054             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
3057             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
3059             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
3063     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
3064     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " k_factor=" & NumberList(Array(kFactor)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3066     Set feature = doc.FeatureManager.CreateFeature(flangeData)
3067     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
3069     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
3070     If radius > 0# Or kFactor > 0# Then FlangeBendReadBack feature, radius, kFactor
3071     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
3072         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
3074     Set FlangeFeature = feature
End Function

Private Sub FlangeBendReadBack(ByVal feature As Object, ByVal radius As Double, ByVal kFactor As Double)
    ' S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck.
    Dim readData As Object, readAllowance As Object, readText As String, readFailures As String, readK As Double
    stepLabel = currentIdentity & ": GetDefinition"
3081     Set readData = feature.GetDefinition()
3082     Require readData, "Edge flange feature data unavailable for the bend read-back"
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3084     readText = "edge flange bend read-back: UseDefaultBendRadius=" & CStr(readData.UseDefaultBendRadius) & " BendRadius(mm)=" & NumberList(Array(readData.BendRadius * 1000#))
3085     If radius > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3087         If readData.UseDefaultBendRadius Or Abs(readData.BendRadius - radius) > 0.0000001 Then readFailures = readFailures & " bend radius " & NumberList(Array(readData.BendRadius * 1000#)) & " mm (default " & CStr(readData.UseDefaultBendRadius) & "), wanted " & NumberList(Array(radius * 1000#))
    End If
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
3090     Set readAllowance = readData.GetCustomBendAllowance()
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3092     readText = readText & "; UseDefaultBendAllowance=" & CStr(readData.UseDefaultBendAllowance)
3093     If readAllowance Is Nothing Then
3094         readText = readText & " allowance=unavailable"
    Else
    stepLabel = currentIdentity & ": KFactor"
3097         readK = readAllowance.KFactor
    stepLabel = currentIdentity & ": Type"
3099         readText = readText & " allowance type=" & CStr(readAllowance.Type) & " KFactor=" & NumberList(Array(readK))
    End If
3101     If kFactor > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3103         If readData.UseDefaultBendAllowance Or readAllowance Is Nothing Then
3104             readFailures = readFailures & " K-factor from the default allowance, wanted " & NumberList(Array(kFactor))
        ElseIf readAllowance.Type <> swBendAllowanceKFactor Or Abs(readK - kFactor) > 0.000001 Then
    stepLabel = currentIdentity & ": Type"
3107             readFailures = readFailures & " K-factor " & NumberList(Array(readK)) & " type " & CStr(readAllowance.Type) & ", wanted " & NumberList(Array(kFactor))
        End If
    End If
3110     AppendLog currentFolder, currentIdentity, "option", 0, 0, readText
3111     If Len(readFailures) > 0 Then Err.Raise 5, , "The flange kept" & readFailures & ": " & readText
End Sub

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
3117     If reliefType = swCornerCircularRelief Then
3118         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
3120         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
3122         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
3124         kept = cornerItem.SlotLength
    Else
3126         Exit Sub
    End If
3128     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
3135     lengthMode = probeCandidate
3136     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
3137     MultiEdgeLength = height
3138     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
3139     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
3140     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
3150     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
3152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3154     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
3155     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
3157     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
3159     reliefError = cornerData.CollectAllCorners(reliefType, corners)
3160     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
3164         RecordMitigation "corner-relief-body-scope", True, True
3165         bodyList = SolidBodies()
3166         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
3167         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
3169         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
3171         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
3172         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
3173         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
3174         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
3176         reliefError = cornerData.CollectAllCorners(reliefType, corners)
3177         If reliefError = swCornerReliefError_InvalidBody Then
3178             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
3180             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
3181             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
3183             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
3185         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
3187     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
3188     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
3189     For index = LBound(corners) To UBound(corners)
3190         Set cornerItem = corners(index)
3191         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
3193             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
3195             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
3197             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
3202     For index = LBound(corners) To UBound(corners)
3203         Set cornerItem = corners(index)
3204         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3207     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
3208     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
3209     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
3219     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3221     b = edge.GetEndVertex().GetPoint()
3222     length = PointDistance(a, b)
3223     If kind = "width" Then
3224         If PointDistance(corner, b) < 0.000000001 Then
3225             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
3227             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
3229         startAt = firstValue: endAt = firstValue + secondValue
    Else
3231         k = 0
3232         For i = 1 To 2
3233             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
3235         If b(k) < a(k) Then
3236             swap = a: a = b: b = swap
        End If
3238         startAt = firstValue: endAt = length - secondValue
    End If
3240     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
3241     For i = 0 To 2
3242         unit(i) = (b(i) - a(i)) / length
3243         startPoint(i) = a(i) + unit(i) * startAt
3244         endPoint(i) = a(i) + unit(i) * endAt
    Next i
3246     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
3253     first = LBound(matrix)
3254     du = pb(0) - pa(0): dv = pb(1) - pa(1)
3255     length = Sqr(du * du + dv * dv)
3256     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
3257     nu = -dv / length: nv = du / length
3258     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
3259     If component * side < 0 Then
3260         nu = -nu: nv = -nv: component = -component
    End If
3262     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
3263     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
3274     candidate = probeCandidate
3275     If Len(candidate) = 0 Then candidate = "reverse-false"
3276     reverseSide = (Right$(candidate, 12) = "reverse-true")
3277     before = MeasuredExtreme(hemAxis, 1)
3278     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
3279     target(0) = x: target(1) = y: target(2) = z
3280     If Left$(candidate, 15) = "edge-other-face" Then
3281         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
3284     doc.ClearSelection2 True
3285     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
3286     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
3288     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
3289     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
3291     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
3292     after = MeasuredExtreme(hemAxis, 1)
3293     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
3294     added = volumeAfter - volumeBefore
3295     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
3296     If added < 0.001 Then
3297         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
3298         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
3300     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
3301     middle = before - thickness * 1000# / 2#
3302     delta = centroid - middle
3303     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
3304     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
3305     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
3306     probeNote = noteText
3307     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
3312     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
3313     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
3314         RecordMitigation "hem-edge-at-flange-top", False, True
3315         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3320     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
3330     matrix = view.ModelToViewTransform.ArrayData
3331     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3332     first = LBound(matrix)
3333     For i = 0 To 5
3334         ones = 0
3335         zeros = 0
3336         For j = 0 To 2
3337             If i < 3 Then
3338                 value = CDbl(matrix(first + 3 * i + j))
            Else
3340                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3342             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3343             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3345         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3347     For i = 0 To 2
3348         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3355     first = LBound(matrix)
3356     For j = 0 To 2
3357         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3359     For i = 0 To 2
3360         For j = 0 To 2
3361             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3364     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3368     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3376     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3381     For i = 0 To 2
3382         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3384     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3390     stored = record(key)
3391     If convert = 0 Then
3392         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3394         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
3405     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
3407     matrix = view.ModelToViewTransform.ArrayData
3408     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
3410     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3411     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3412     Set found = New Collection
3413     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3415         Set curve = entity.GetCurve()
3416         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3418             If curve.IsLine() Then
3419                 Set record = CreateObject("Scripting.Dictionary")
3420                 record("kind") = "line"
3421                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3423                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3425                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3427                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3430                 parameters = curve.CircleParams
3431                 Set record = CreateObject("Scripting.Dictionary")
3432                 record("kind") = "circle"
3433                 Set record("entity") = entity
3434                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3436                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3441     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3442     chosen = -1
3443     For convert = 0 To 1
3444         ok = True
3445         For Each record In found
3446             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3447             If record("kind") = "line" Then
3448                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3451         If ok Then
3452             chosen = convert
3453             Exit For
        End If
    Next convert
3456     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3457     spaceName = IIf(chosen = 0, "model", "view")
3458     For Each record In found
3459         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3460         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3462     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3468     For Each record In records
3469         If record("kind") = "line" Then
3470             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3471                 Set PlanSingle = record
3472                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3481     For Each record In records
3482         If record("kind") = "circle" Then
3483             If NearFlat(record("a"), point) Then
3484                 Set PlanReference = record
3485                 Exit Function
            End If
        End If
    Next record
3489     For Each record In records
3490         If record("kind") = "line" Then
3491             a = record("a")
3492             b = record("b")
3493             runX = b(0) - a(0)
3494             runY = b(1) - a(1)
3495             size = Sqr(runX * runX + runY * runY)
3496             If size > 0.000000001 Then
3497                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3498                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3499                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3500                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3501                         Set PlanReference = record
3502                         Exit Function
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
3514     dx = second(0) - first(0)
3515     dy = second(1) - first(1)
3516     length = Sqr(dx * dx + dy * dy)
3517     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3518     Set lineRecord = PlanSingle(records, first, second)
3519     If Not lineRecord Is Nothing Then
3520         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3522         DimensionPlan.Add lineRecord
3523         Exit Function
    End If
3525     Set one = PlanReference(records, first, dx / length, dy / length)
3526     Set two = PlanReference(records, second, dx / length, dy / length)
3527     If one Is Nothing Or two Is Nothing Then Exit Function
3528     If one Is two Then Exit Function
3529     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3531     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3533     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3537     On Error GoTo Failed
3538     Pick entity, appendSelection, 0
3539     TryPick = True
3540     Exit Function
Failed:
3542     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3549     doc.ClearSelection2 True
3550     If source Is Nothing Then
3551         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3553         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3556         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3558         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3560         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3562     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3564     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3566     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3567         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3569         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3571         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3573         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3574         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3576     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3582     For Each record In plan
3583         If Len(kinds) > 0 Then kinds = kinds & "+"
3584         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3587     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3589     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3591     doc.ClearSelection2 True
3592     Set pickView = view
3593     i = 0
3594     For Each record In plan
3595         If Not TryPick(record("entity"), i > 0) Then
3596             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3598             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3599             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3601         i = i + 1
    Next record
3603     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3605     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3607     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3609     Set display = doc.AddDimension2(textX, textY, 0#)
3610     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3612     Set dimensionValue = display.GetDimension2(0)
3613     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3615     measured = dimensionValue.SystemValue / 0.001
3616     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3618     doc.ClearSelection2 True
3619     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3625     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3627     Set view = drawingInterface.GetFirstView()
3628     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3630         Set display = view.GetFirstDisplayDimension5()
3631         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3633             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3634             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3636             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3638             If seen.Exists(key) Then
3639                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3642                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3645             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3648         Set view = view.GetNextView()
    Loop
3650     For i = LBound(expected) To UBound(expected)
3651         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3653         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3654         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3656             seen.Remove key
        Else
3658             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3662     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3663     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3674     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3676     Set sheetObject = drawingInterface.GetCurrentSheet()
3677     Require sheetObject, "The new drawing has no current sheet"
3678     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3680     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3681     labels = Array("base", "vertical", "beside")
3682     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3683     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3684     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3685     For k = 0 To 2
3686         Set activeView = views(k)
3687         axes(k) = ViewDrop(activeView)
3688         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3690         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3692     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3693     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3694     ReDim expected(UBound(dims))
3695     For index = 0 To UBound(dims)
3696         dimensionItem = dims(index)
3697         expected(index) = CDbl(dimensionItem(0))
3698         chosenView = -1
3699         For k = 0 To 2
3700             If Not cacheDone(k) Then
3701                 Set activeView = views(k)
3702                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3703                 cacheDone(k) = True
            End If
3705             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3706             If Not plan Is Nothing Then
3707                 chosenView = k
3708                 Exit For
            End If
        Next k
3711         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3712         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3714         outline = activeView.GetOutline()
3715         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3716         text = ""
    stepLabel = currentIdentity & ": Count"
3718         For k = 0 To plan.Count - 1
3719             If k > 0 Then text = text & " + "
3720             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3723         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3725     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3732     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3734     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3735     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3737     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3738     If Err.Number = 0 Then SaveFile path
3739     failureNumber = Err.Number
3740     failure = Err.Description
3741     failingStep = stepLabel
3742     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3744     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3745     stepLabel = failingStep
3746     On Error GoTo 0
3747     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3748     stepLabel = currentIdentity & ": DXF file check"
3749     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3751     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3753     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3755     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3760     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3761     Set BreakCornerFeature = NewestFeature()
3762     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3764     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3770     Set FoldedFlatPattern = FindFeature("FlatPattern")
3771     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3773     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3774     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3775     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3787     along = distance: across = distance * Tan(angle)
3788     If wantFlipped Then
3789         wanted = across: other = along
    Else
3791         wanted = along: other = across
    End If
3793     flipBit = wantFlipped
3794     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3796         doc.ClearSelection2 True
3797         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3798         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3800         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3801         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3802         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3804         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3805         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3806         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3807         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3808         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3810         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3812         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3814         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3815         flipBit = Not flipBit
    Next attempt
3817     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3818     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3825     RecordMitigation "fillet3-variable-doc-example", True, True
3826     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3828     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3830         doc.ClearSelection2 True
3831         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3834     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3835     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3846     RecordMitigation "fillet-variable-featuredata", True, True
3847     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3848     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3849     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3851     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3853     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3854     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3856     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3857     Set edgeArray(0) = edge
3858     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3860     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3862     count = filletData.FilletItemsCount
3863     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3865         RecordMitigation "fillet-variable-access-selections", True, True
3866         firstCount = count
3867         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3868         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3870         accessed = filletData.AccessSelections(doc, Nothing)
3871         failureNumber = Err.Number
3872         failure = Err.Description
3873         Err.Clear
3874         On Error GoTo 0
3875         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3879             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3880             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3882         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3884         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3886         count = filletData.FilletItemsCount
3887         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3889             If accessed Then filletData.ReleaseSelectionAccess
3890             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3892         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3895     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3897     Set ends(1) = edge.GetEndVertex()
3898     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3900         Set filletItem = filletData.GetFilletItemAtIndex(index)
3901         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3902         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3904         point = filletItem.GetPoint()
3905         failure = Err.Description
3906         If Err.Number <> 0 Then point = Empty
3907         Err.Clear
3908         On Error GoTo 0
3909         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3910         matched = -1
3911         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3913             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3915         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3916         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3917         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3919         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3922     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3924     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3925     If VariableFilletFeatureData Is Nothing Then
3926         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3928         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3934     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3939     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3940     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3946     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3948     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3949     If Err.Number <> 0 Then
3950         Err.Clear
3951         SelectionDetail = "sel=?"
3952         Exit Function
    End If
3954     For i = 1 To total
3955         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3957         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3966         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3968         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3970     Err.Clear
3971     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3977     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3979     point = vertex.GetPoint()
3980     If Err.Number <> 0 Or Not IsArray(point) Then
3981         Err.Clear
3982         VertexText = "?"
3983         Exit Function
    End If
3985     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3991     ItemKind = "?"
3992     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3994     found = target.GetPoint()
3995     If Err.Number = 0 Then
3996         ItemKind = "V"
3997         Exit Function
    End If
3999     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
4001     Set found = target.GetCurve()
4002     If Err.Number = 0 Then ItemKind = "E"
4003     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
4009     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4011     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
4012     If Err.Number <> 0 Or filletData Is Nothing Then
4013         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
4014         Err.Clear
4015         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
4018     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
4020     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
4022     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
4024     text = text & " n1=" & CStr(filletData.FilletItemsCount)
4025     Set edgeArray(0) = edge
4026     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
4028     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
4030     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
4032     Set item = filletData.GetFilletItemAtIndex(0)
4033     If item Is Nothing Then
4034         text = text & " item0=none"
    Else
4036         text = text & " item0=" & ItemKind(item)
    End If
4038     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
4039     Err.Clear
4040     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
4045     If Len(steps) > 0 Then steps = steps & " "
4046     If Err.Number <> 0 Then
4047         steps = steps & label & "=ERR"
    Else
4049         steps = steps & label & "=ok"
    End If
4051     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
4060     On Error Resume Next
4061     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4063     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
4064     If Err.Number <> 0 Or varFilletData Is Nothing Then
4065         NoteAdd "def=none " & Left$(Err.Description, 40)
4066         Err.Clear
4067         Exit Function
    End If
4069     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
4071     count = varFilletData.FilletEdgeCount
4072     steps = "ne=" & CStr(count)
4073     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
4075     varFilletData.DefaultRadius = startRadius
4076     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
4078     varFilletData.SetRadius vertex0, startRadius
4079     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
4081     varFilletData.SetRadius vertex1, endRadius
4082     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
4084     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
4086     radius1 = varFilletData.GetRadius(vertex1) * 1000#
4087     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
4088     Err.Clear
4089     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4091     Set created = doc.FeatureManager.CreateFeature(varFilletData)
4092     If Err.Number <> 0 Then
4093         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
4094         Err.Clear
4095         Exit Function
    End If
4097     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
4103     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
4105     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
4107     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4109     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
4110     If Err.Number <> 0 Then
4111         FilletControlPoint = "ERR"
    Else
4113         FilletControlPoint = YesNo(picked)
    End If
4115     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
4125     chosen = probeCandidate
4126     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
4127     middle = (startRadius + endRadius) / 2#
4128     options = 1 Or 4 Or 64 Or 128
4129     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
4130     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
4132     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
4134     Set vertices(1) = edge.GetEndVertex()
4135     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
4136     beforeName = NewestName()
4137     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
4139     doc.ClearSelection2 True
4140     Pick edge, False, 1
4141     If chosen = "createfeature-varfillet-data" Then
4142         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
4144         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
4145         NoteAdd "before call " & SelectionDetail()
4146         pairZero(0) = 0#: pairZero(1) = 0#
4147         zeroPair = pairZero
4148         oneZero(0) = 0#
4149         zeroOne = oneZero
4150         onePoint(0) = middle
4151         pointRadius = onePoint
4152         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
4155                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
4158                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
4161                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
4163                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
4166     If Not feature Is Nothing Then returnText = "feature"
4167     NoteAdd "ret=" & returnText
4168     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
4170         Set newest = NewestFeature()
4171         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
4173             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
4175                 NoteAdd "newest=" & newest.Name
4176                 Set feature = newest
            End If
        End If
    End If
4180     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
4184     If value Then
4185         YesNo = "True"
    Else
4187         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4196     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4198     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4200     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
4201     If selected Or after = before + 1 Then
4202         If Not selected Then
4203             RecordMitigation "feature-select2-false-but-selected", True, True
4204             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
4206         Exit Sub
    End If
4208     If Len(byNameType) > 0 Then
4209         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4211         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4213         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
4214             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
4215             Exit Sub
        End If
    End If
4218     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
4224     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
4225     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4227         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4229         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4231         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
4232         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
4233         If grew = 1 Then
4234             If i > 0 Then
4235                 RecordMitigation "start-point-select-type", True, True
4236                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
4238             SelectStartPoint = CStr(kinds(i))
4239             Exit Function
        End If
    Next i
4242     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
4248     If candidate Is Nothing Then
4249         Set made = NewestFeature()
    Else
4251         Set made = candidate
    End If
4253     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
4255     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
4257     shown = made.Name
4258     For Each piece In Split(LCase$(wanted), "|")
4259         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
4261     If shown = beforeName Or Not found Then
4262         stepLabel = currentIdentity & ": " & apiName
4263         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
4265     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
4270     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
4272     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
4276     If returned Then Exit Sub
4277     RecordMitigation "variable-helix-call-returned-false", False, True
4278     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
4286     Set helixData = helix.GetDefinition()
4287     If helixData Is Nothing Then
4288         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
4289         Exit Sub
    End If
4291     pitchCount = "n/a"
4292     If wantVariable Then
4293         pitchCount = "unreadable"
4294         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
4296         pitchCount = CStr(helixData.PitchCount)
4297         If Err.Number <> 0 Then pitchCount = "unreadable"
4298         Err.Clear
4299         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
4302     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
4304     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
4309     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
4310     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
4312         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
4314     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
4316         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
4318     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
4320         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
4322     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
4323     If wantVariable And IsNumeric(pitchCount) Then
4324         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
4326     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
4333     doc.ClearSelection2 True
4334     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
4335     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
4337     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
4338     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
4339     HelixReadBack made, expected, label, False, 0
4340     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
4349     chosen = probeCandidate
4350     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
4351     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
4353     doc.ClearSelection2 True
4354     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4356         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4358         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
4360         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
4362     beforeName = NewestName()
4363     probeNote = ""
4364     NoteAdd chosen & ": Helixdef " & CStr(defined)
4365     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
4366     If Len(returns) > 0 Then returns = returns & " "
4367     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
4368     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
4370         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
4372         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
4374     For i = 1 To (UBound(regions) + 1) \ 3 - 1
4375         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
4376         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
4378     NoteAdd returns
4379     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
4380     editing = "?"
4381     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4383     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
4384     Err.Clear
4385     On Error GoTo 0
4386     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
4388     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
4389     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
4390     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
4391     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
4392     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
4397     If failed Then
4398         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
4400         HelixReturnText = "-"
    ElseIf CBool(returned) Then
4402         HelixReturnText = "T"
    Else
4404         HelixReturnText = "F"
4405         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
4411     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
4413     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
4414     failed = (Err.Number <> 0)
4415     Err.Clear
4416     On Error GoTo 0
4417     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4422     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4424     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4425     failed = (Err.Number <> 0)
4426     Err.Clear
4427     On Error GoTo 0
4428     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4433     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4435     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4436     failed = (Err.Number <> 0)
4437     Err.Clear
4438     On Error GoTo 0
4439     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4444     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4446     returned = doc.ForceRebuild3(True)
4447     failed = (Err.Number <> 0)
4448     Err.Clear
4449     On Error GoTo 0
4450     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4455     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4464     Set reference = curveFeature.GetSpecificFeature2()
4465     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4467     Set firstEdge = reference.GetFirstSegment()
4468     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4470     Set curveObject = firstEdge.GetCurve()
4471     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4473     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4475     values = curveObject.Evaluate2(startParameter, 1)
4476     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4477     first = LBound(values)
4478     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4479     For i = 0 To 2
4480         helixStart(i) = CDbl(values(first + i))
4481         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4483     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4484     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4485     For i = 0 To 2
4486         helixTangent(i) = helixTangent(i) / length
    Next i
4488     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4495     Set reference = curveFeature.GetSpecificFeature2()
4496     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4498     Set edge = reference.GetFirstSegment()
4499     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4500     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4502         count = reference.GetSegmentCount()
4503         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4505             Set edge = reference.GetNextSegment()
4506             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4509     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4516     helixEndKnown = False
4517     On Error GoTo Unavailable
4518     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4520     Set curveObject = lastEdge.GetCurve()
4521     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4523     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4525     values = curveObject.Evaluate2(endParameter, 1)
4526     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4527     first = LBound(values)
4528     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4529     For i = 0 To 2
4530         helixEnd(i) = CDbl(values(first + i))
4531         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4533     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4534     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4535     For i = 0 To 2
4536         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4538     helixEndKnown = True
4539     Exit Sub
Unavailable:
4541     helixEndKnown = False
4542     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4549     Set edge = CurveEdge(curveFeature, wantEnd)
4550     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4552         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4555         Set vertex = edge.GetStartVertex()
    End If
4557     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4559     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4561     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4563     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4565     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4567     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4568     If wantEnd Then
4569         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4571         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4579     If PlaneHas("path-by-name") Then
4580         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4582         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4585     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4586     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4588         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4590         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4591         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4594         Set reference = curveFeature.GetSpecificFeature2()
4595         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4597         count = reference.GetSegmentCount()
4598         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4600         Set edge = reference.GetFirstSegment()
4601         For i = 1 To count
4602             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4604             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4606             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4608             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4610             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4613         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4614         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4616         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4625     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4627         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4629     SelectSweepPath curveFeature
4630     If PlaneHas("circular-profile") Then
4631         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4633         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4636         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4637         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4639         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4641         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4643         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4645         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4647         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4649         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4652         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4654     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4655         DiagEndFaces
4656         NoteProbe
    End If
4658     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4664     baseName = itemName
4665     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4666     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4671     PlaneBase = ""
4672     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4673     PlaneBase = probeCandidate
4674     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4679     PlaneHas = False
4680     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4685     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4690     For i = LBound(values) To UBound(values)
4691         If i > LBound(values) Then text = text & ","
4692         text = text & NoteNumber(CDbl(values(i)))
    Next i
4694     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4700     first = LBound(matrix)
4701     scaleFactor = CDbl(matrix(first + 12))
4702     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4703     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4704     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4705     For i = 0 To 2
4706         For j = 0 To 2
4707             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4710     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4714     diagLengthKnown = False
4715     diagLength = 0#
4716     diagEdges = 0
4717     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4718     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4726     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4727     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4728     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4729     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4730     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4731     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4732     text = text & " pierce=" & diagPierceText
4733     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4740     diagLengthKnown = False
4741     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4743     Set reference = curveFeature.GetSpecificFeature2()
4744     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4746     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4748     Set edge = reference.GetFirstSegment()
4749     For i = 1 To edgeCount
4750         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4752         Set curve = edge.GetCurve()
4753         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4755         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4757         total = total + curve.GetLength3(lowParameter, highParameter)
4758         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4760         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4762     diagLength = total * 1000#
4763     diagEdges = edgeCount
4764     diagLengthKnown = True
4765     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4767     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4774     diagCentreText = ""
4775     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4777     Set centrePoint = circleSegment.GetCenterPoint2()
4778     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4780     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4782     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4784     sz = centrePoint.Z
4785     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4787     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4788     If Err.Number <> 0 Then GoTo Finish
4789     If Not MatrixUsable(matrix) Then GoTo Finish
4790     model = MatrixInversePoint(matrix, sx, sy, sz)
4791     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4792     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4794     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4800     diagFacesText = ""
4801     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4803     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4804     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4805     For i = LBound(bodies) To UBound(bodies)
4806         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4808         faces = body.GetFaces()
4809         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4810         For j = LBound(faces) To UBound(faces)
4811             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4813             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4815                 box = face.GetBox()
4816                 If Err.Number = 0 And IsArray(box) Then
4817                     first = LBound(box)
4818                     count = count + 1
4819                     If count <= 3 Then
4820                         If Len(text) > 0 Then text = text & ";"
4821                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4824                 Err.Clear
            End If
4826             Err.Clear
        Next j
    Next i
4829     diagFacesText = text
4830     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4832     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4837     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4844     doc.SketchManager.Insert3DSketch True
4845     callInputs = "coordinates(m)=" & NumberList(Array(x, y, z))
4846     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4848     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4849     EndEntity
4850     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4852     doc.SketchManager.Insert3DSketch True
4853     Set sketchFeature = NewestFeature()
4854     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4856     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4858     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4860     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4862     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4870     DiagReset
4871     CurveStart curveFeature
4872     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4873     note = ""
4874     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4875     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4877     CurveEnd curveFeature
4878     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4879     DiagCurveLength curveFeature
4880     chosen = PlaneBase()
4881     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4883     doc.ClearSelection2 True
4884     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4885     first = swRefPlaneReferenceConstraint_Perpendicular
4886     second = swRefPlaneReferenceConstraint_Coincident
4887     If chosen = "origin-on-curve" Then
4888         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4889         second = 0
4890         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4892         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4894         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4896         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4898     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4899     NoteProbe
4900     summary = SelectionSummary()
4901     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4903     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4904     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4905     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4910     If helixStartKnown Then
4911         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4913         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4921     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4923     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4924     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4925     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4926     first = LBound(matrix)
4927     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4928     If dotValue > 1# Then dotValue = 1#
4929     If dotValue < 0.000000000001 Then
4930         angle = 1.5707963267949
    Else
4932         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4934     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4936     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4937     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4938     NoteProbe
4939     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4942         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4943         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4944         If dotValue > 1# Then dotValue = 1#
4945         If dotValue < 0.000000000001 Then
4946             farAngle = 1.5707963267949
        Else
4948             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4950         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4952         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4953             RecordMitigation "profile-plane-through-curve-end", True, True
4954             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4955             For i = 0 To 2
4956                 helixStart(i) = helixEnd(i)
4957                 helixTangent(i) = helixEndTangent(i)
            Next i
4959             localValues = farValues
4960             angle = farAngle
4961             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4964     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4965     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4971     doc.ClearSelection2 True
4972     sketchPlane = "on_plane"
4973     Require planeFeature, "Profile plane was not built"
4974     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4976     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4978     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4983     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4984     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4985     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4992     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4994         diagPierceText = "off"
4995         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4996         Exit Sub
    End If
4998     diagPierceText = "on"
4999     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
5001     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
5003     Set centrePoint = circleSegment.GetCenterPoint2()
5004     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
5006     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
5008     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
5010     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5012     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5014     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
5015     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
5017     doc.SketchAddConstraints "sgATPIERCE"
5018     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
5019     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
5021     doc.ClearSelection2 True
5022     Exit Sub
Skipped:
5024     reason = Err.Description
5025     On Error Resume Next
5026     RecordMitigation "pierce-relation-skipped", True, True
5027     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
5028     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
5030     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
5034     Select Case index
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
5189     Select Case index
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
5344     Select Case index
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
5356     Select Case index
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
5511     checkFailures = ""
5512     checkReport = ""
5513     Select Case index
        Case 0
5515             ExpectVolume 6000.0#
5516             ExpectBound 0, -1, -10.0#
5517             ExpectBound 1, -1, -15.0#
5518             ExpectBound 2, -1, 0.0#
5519             ExpectBound 0, 1, 10.0#
5520             ExpectBound 1, 1, 15.0#
5521             ExpectBound 2, 1, 10.0#
        Case 1
5523             ExpectVolume 7200.0#
5524             ExpectBound 0, -1, -10.0#
5525             ExpectBound 1, -1, -15.0#
5526             ExpectBound 2, -1, 0.0#
5527             ExpectBound 0, 1, 10.0#
5528             ExpectBound 1, 1, 15.0#
5529             ExpectBound 2, 1, 12.0#
        Case 2
5531             ExpectVolume 62831.85#
5532             ExpectBound 0, -1, -30.0#
5533             ExpectBound 1, -1, -30.0#
5534             ExpectBound 2, -1, 0.0#
5535             ExpectBound 0, 1, 30.0#
5536             ExpectBound 1, 1, 30.0#
5537             ExpectBound 2, 1, 40.0#
        Case 3
5539             ExpectVolume 47123.89#
5540             ExpectBound 2, -1, 0.0#
5541             ExpectBound 2, 1, 40.0#
        Case 4
5543             ExpectVolume 5803.65#
5544             ExpectBound 0, -1, -10.0#
5545             ExpectBound 1, -1, -15.0#
5546             ExpectBound 2, -1, 0.0#
5547             ExpectBound 0, 1, 10.0#
5548             ExpectBound 1, 1, 15.0#
5549             ExpectBound 2, 1, 10.0#
        Case 5
5551             ExpectVolume 5671.7#
5552             ExpectBound 0, -1, -10.0#
5553             ExpectBound 1, -1, -15.0#
5554             ExpectBound 2, -1, 0.0#
5555             ExpectBound 0, 1, 10.0#
5556             ExpectBound 1, 1, 15.0#
5557             ExpectBound 2, 1, 10.0#
        Case 6
5559             ExpectVolume 5991.42#
5560             ExpectBound 0, -1, -10.0#
5561             ExpectBound 1, -1, -15.0#
5562             ExpectBound 2, -1, 0.0#
5563             ExpectBound 0, 1, 10.0#
5564             ExpectBound 1, 1, 15.0#
5565             ExpectBound 2, 1, 10.0#
        Case 7
5567             ExpectVolume 5980.69#
5568             ExpectBound 0, -1, -10.0#
5569             ExpectBound 1, -1, -15.0#
5570             ExpectBound 2, -1, 0.0#
5571             ExpectBound 0, 1, 10.0#
5572             ExpectBound 1, 1, 15.0#
5573             ExpectBound 2, 1, 10.0#
        Case 8
5575             ExpectVolume 5982.83#
5576             ExpectBound 0, -1, -10.0#
5577             ExpectBound 1, -1, -15.0#
5578             ExpectBound 2, -1, 0.0#
5579             ExpectBound 0, 1, 10.0#
5580             ExpectBound 1, 1, 15.0#
5581             ExpectBound 2, 1, 10.0#
        Case 9
5583             ExpectBound 0, -1, -10.0#
5584             ExpectBound 1, -1, -15.0#
5585             ExpectBound 2, -1, 0.0#
5586             ExpectBound 0, 1, 10.0#
5587             ExpectBound 1, 1, 15.0#
5588             ExpectBound 2, 1, 10.0#
        Case 10
5590             ExpectBound 0, -1, -10.0#
5591             ExpectBound 1, -1, -15.0#
5592             ExpectBound 2, -1, 0.0#
5593             ExpectBound 0, 1, 10.0#
5594             ExpectBound 1, 1, 15.0#
5595             ExpectBound 2, 1, 10.0#
        Case 11
5597             ExpectVolume 5990.0#
5598             ExpectBound 0, -1, -10.0#
5599             ExpectBound 1, -1, -15.0#
5600             ExpectBound 2, -1, 0.0#
5601             ExpectBound 0, 1, 10.0#
5602             ExpectBound 1, 1, 15.0#
5603             ExpectBound 2, 1, 10.0#
        Case 12
5605             ExpectVolume 5977.5#
5606             ExpectBound 0, -1, -10.0#
5607             ExpectBound 1, -1, -15.0#
5608             ExpectBound 2, -1, 0.0#
5609             ExpectBound 0, 1, 10.0#
5610             ExpectBound 1, 1, 15.0#
5611             ExpectBound 2, 1, 10.0#
        Case 13
5613             ExpectVolume 5980.0#
5614             ExpectBound 0, -1, -10.0#
5615             ExpectBound 1, -1, -15.0#
5616             ExpectBound 2, -1, 0.0#
5617             ExpectBound 0, 1, 10.0#
5618             ExpectBound 1, 1, 15.0#
5619             ExpectBound 2, 1, 10.0#
        Case 14
5621             ExpectVolume 5980.0#
5622             ExpectBound 0, -1, -10.0#
5623             ExpectBound 1, -1, -15.0#
5624             ExpectBound 2, -1, 0.0#
5625             ExpectBound 0, 1, 10.0#
5626             ExpectBound 1, 1, 15.0#
5627             ExpectBound 2, 1, 10.0#
        Case 15
5629             ExpectVolume 5976.91#
5630             ExpectBound 0, -1, -10.0#
5631             ExpectBound 1, -1, -15.0#
5632             ExpectBound 2, -1, 0.0#
5633             ExpectBound 0, 1, 10.0#
5634             ExpectBound 1, 1, 15.0#
5635             ExpectBound 2, 1, 10.0#
        Case 16
5637             ExpectVolume 5976.91#
5638             ExpectBound 0, -1, -10.0#
5639             ExpectBound 1, -1, -15.0#
5640             ExpectBound 2, -1, 0.0#
5641             ExpectBound 0, 1, 10.0#
5642             ExpectBound 1, 1, 15.0#
5643             ExpectBound 2, 1, 10.0#
        Case 17
5645             ExpectVolume 2098.5#
5646             ExpectBound 0, -1, -10.0#
5647             ExpectBound 1, -1, -15.0#
5648             ExpectBound 2, -1, 0.0#
5649             ExpectBound 0, 1, 10.0#
5650             ExpectBound 1, 1, 15.0#
5651             ExpectBound 2, 1, 10.0#
        Case 18
5653             ExpectVolume 2672.0#
5654             ExpectBound 0, -1, -10.0#
5655             ExpectBound 1, -1, -15.0#
5656             ExpectBound 2, -1, 0.0#
5657             ExpectBound 0, 1, 10.0#
5658             ExpectBound 1, 1, 15.0#
5659             ExpectBound 2, 1, 10.0#
        Case 19
5661             ExpectVolume 11623.01#
5662             ExpectBound 0, -1, 0.0#
5663             ExpectBound 1, -1, 0.0#
5664             ExpectBound 2, -1, 0.0#
5665             ExpectBound 0, 1, 60.0#
5666             ExpectBound 1, 1, 40.0#
5667             ExpectBound 2, 1, 5.0#
        Case 20
5669             ExpectVolume 11497.35#
5670             ExpectBound 0, -1, 0.0#
5671             ExpectBound 1, -1, 0.0#
5672             ExpectBound 2, -1, 0.0#
5673             ExpectBound 0, 1, 60.0#
5674             ExpectBound 1, 1, 40.0#
5675             ExpectBound 2, 1, 5.0#
        Case 21
5677             ExpectVolume 13288.94#
5678             ExpectBound 0, -1, -30.0#
5679             ExpectBound 1, -1, -30.0#
5680             ExpectBound 2, -1, 0.0#
5681             ExpectBound 0, 1, 30.0#
5682             ExpectBound 1, 1, 30.0#
5683             ExpectBound 2, 1, 5.0#
        Case 22
5685             ExpectVolume 13006.19#
5686             ExpectBound 0, -1, -30.0#
5687             ExpectBound 1, -1, -30.0#
5688             ExpectBound 2, -1, 0.0#
5689             ExpectBound 0, 1, 30.0#
5690             ExpectBound 1, 1, 30.0#
5691             ExpectBound 2, 1, 5.0#
        Case 23
5693             ExpectVolume 6250.0#
5694             ExpectBound 0, -1, -10.0#
5695             ExpectBound 1, -1, -20.0#
5696             ExpectBound 2, -1, 0.0#
5697             ExpectBound 0, 1, 10.0#
5698             ExpectBound 1, 1, 20.0#
5699             ExpectBound 2, 1, 10.0#
        Case 24
5701             ExpectVolume 6300.0#
5702             ExpectBound 0, -1, -10.0#
5703             ExpectBound 1, -1, -20.0#
5704             ExpectBound 2, -1, 0.0#
5705             ExpectBound 0, 1, 10.0#
5706             ExpectBound 1, 1, 20.0#
5707             ExpectBound 2, 1, 10.0#
        Case 25
5709             ExpectVolume 825.71#
        Case 26
5711             ExpectVolume 1290.17#
        Case 27
5713             ExpectBound 0, -1, -10.0#
5714             ExpectBound 1, -1, -10.0#
5715             ExpectBound 2, -1, 0.0#
5716             ExpectBound 0, 1, 10.0#
5717             ExpectBound 1, 1, 10.0#
5718             ExpectBound 2, 1, 30.0#
        Case 28
5720             ExpectBound 0, -1, -10.0#
5721             ExpectBound 1, -1, -10.0#
5722             ExpectBound 2, -1, 0.0#
5723             ExpectBound 0, 1, 10.0#
5724             ExpectBound 1, 1, 10.0#
5725             ExpectBound 2, 1, 40.0#
        Case 29
5727             ExpectVolume 6000.0#
5728             ExpectSize 0, 20.0#
5729             ExpectSize 1, 30.0#
5730             ExpectSize 2, 10.0#
        Case 30
5732             ExpectVolume 9375.0#
5733             ExpectSize 0, 25.0#
5734             ExpectSize 1, 30.0#
5735             ExpectSize 2, 12.5#
        Case 31
5737             ExpectVolume 392.7#
5738             ExpectBound 0, -1, -5.0#
5739             ExpectBound 1, -1, -5.0#
5740             ExpectBound 2, -1, 15.0#
5741             ExpectBound 0, 1, 5.0#
5742             ExpectBound 1, 1, 5.0#
5743             ExpectBound 2, 1, 20.0#
        Case 32
5745             ExpectVolume 392.7#
5746             ExpectBound 0, -1, -5.0#
5747             ExpectBound 1, -1, -5.0#
5748             ExpectBound 2, -1, 20.0#
5749             ExpectBound 0, 1, 5.0#
5750             ExpectBound 1, 1, 5.0#
5751             ExpectBound 2, 1, 25.0#
        Case 33
5753             ExpectVolume 299.43#
        Case 34
5755             ExpectVolume 318.09#
        Case 35
5757             ExpectVolume 6000.0#
5758             ExpectBound 0, -1, -10.0#
5759             ExpectBound 1, -1, -15.0#
5760             ExpectBound 2, -1, 0.0#
5761             ExpectBound 0, 1, 10.0#
5762             ExpectBound 1, 1, 15.0#
5763             ExpectBound 2, 1, 10.0#
        Case 36
5765             ExpectVolume 6000.0#
5766             ExpectBound 0, -1, -10.0#
5767             ExpectBound 1, -1, -15.0#
5768             ExpectBound 2, -1, 0.0#
5769             ExpectBound 0, 1, 10.0#
5770             ExpectBound 1, 1, 15.0#
5771             ExpectBound 2, 1, 10.0#
        Case 37
5773             ExpectVolume 392.7#
5774             ExpectSize 0, 5.0#
5775             ExpectSize 1, 5.0#
5776             ExpectSize 2, 20.0#
        Case 38
5778             ExpectVolume 12000.0#
5779             ExpectBound 0, -1, 0.0#
5780             ExpectBound 1, -1, 0.0#
5781             ExpectBound 2, -1, 0.0#
5782             ExpectBound 0, 1, 100.0#
5783             ExpectBound 1, 1, 60.0#
5784             ExpectBound 2, 1, 2.0#
5785             ExpectSheet "bend_radius", 1.0#
5786             ExpectSheet "k_factor", 0.44#
5787             ExpectSheet "thickness", 2.0#
        Case 39
5789             ExpectVolume 15000.0#
5790             ExpectBound 0, -1, 0.0#
5791             ExpectBound 1, -1, 0.0#
5792             ExpectBound 2, -1, 0.0#
5793             ExpectBound 0, 1, 100.0#
5794             ExpectBound 1, 1, 60.0#
5795             ExpectBound 2, 1, 2.5#
5796             ExpectSheet "bend_radius", 1.0#
5797             ExpectSheet "k_factor", 0.44#
5798             ExpectSheet "thickness", 2.5#
        Case 40
5800             ExpectVolume 15428.32#
5801             ExpectBound 0, -1, 0.0#
5802             ExpectBound 1, -1, 0.0#
5803             ExpectBound 2, -1, 0.0#
5804             ExpectBound 0, 1, 100.0#
5805             ExpectBound 2, 1, 20.0#
5806             ExpectSheet "bend_radius", 1.0#
5807             ExpectSheet "k_factor", 0.44#
5808             ExpectSheet "thickness", 2.0#
        Case 41
5810             ExpectVolume 16428.32#
5811             ExpectBound 0, -1, 0.0#
5812             ExpectBound 1, -1, 0.0#
5813             ExpectBound 2, -1, 0.0#
5814             ExpectBound 0, 1, 100.0#
5815             ExpectBound 2, 1, 25.0#
5816             ExpectSheet "bend_radius", 1.0#
5817             ExpectSheet "k_factor", 0.44#
5818             ExpectSheet "thickness", 2.0#
        Case 42
5820             ExpectSheet "bend_radius", 1.0#
5821             ExpectSheet "k_factor", 0.44#
5822             ExpectSheet "thickness", 2.0#
        Case 43
5824             ExpectSheet "bend_radius", 1.0#
5825             ExpectSheet "k_factor", 0.44#
5826             ExpectSheet "thickness", 2.0#
        Case 44
5828             ExpectSheet "bend_radius", 1.0#
5829             ExpectSheet "k_factor", 0.44#
5830             ExpectSheet "thickness", 2.0#
        Case 45
5832             ExpectBound 0, -1, 0.0#
5833             ExpectBound 1, -1, 0.0#
5834             ExpectBound 2, -1, 0.0#
5835             ExpectBound 0, 1, 100.0#
5836             ExpectBound 2, 1, 20.0#
5837             ExpectSheet "bend_radius", 1.0#
5838             ExpectSheet "k_factor", 0.44#
5839             ExpectSheet "thickness", 2.0#
        Case 46
5841             ExpectBound 0, -1, 0.0#
5842             ExpectBound 1, -1, 0.0#
5843             ExpectBound 2, -1, 0.0#
5844             ExpectBound 0, 1, 100.0#
5845             ExpectBound 2, 1, 20.0#
5846             ExpectSheet "bend_radius", 1.0#
5847             ExpectSheet "k_factor", 0.44#
5848             ExpectSheet "thickness", 2.0#
        Case 47
5850             ExpectVolume 15428.32#
5851             ExpectBound 0, -1, 0.0#
5852             ExpectBound 1, -1, 0.0#
5853             ExpectBound 2, -1, 0.0#
5854             ExpectBound 0, 1, 100.0#
5855             ExpectBound 2, 1, 20.0#
5856             ExpectSheet "bend_radius", 1.0#
5857             ExpectSheet "k_factor", 0.44#
5858             ExpectSheet "thickness", 2.0#
        Case 49
5860             ExpectVolume 15342.48#
5861             ExpectBound 0, -1, 0.0#
5862             ExpectBound 1, -1, 0.0#
5863             ExpectBound 2, -1, 0.0#
5864             ExpectBound 0, 1, 100.0#
5865             ExpectBound 2, 1, 20.0#
5866             ExpectSheet "bend_radius", 2.0#
5867             ExpectSheet "k_factor", 0.3#
5868             ExpectSheet "thickness", 2.0#
        Case 50
5870             ExpectBound 0, -1, 0.0#
5871             ExpectBound 1, -1, 0.0#
5872             ExpectBound 2, -1, 0.0#
5873             ExpectBound 2, 1, 20.0#
5874             ExpectSheet "bend_radius", 1.0#
5875             ExpectSheet "k_factor", 0.44#
5876             ExpectSheet "thickness", 2.0#
        Case 51
5878             ExpectBound 0, -1, 0.0#
5879             ExpectBound 1, -1, 0.0#
5880             ExpectBound 2, -1, 0.0#
5881             ExpectBound 2, 1, 20.0#
5882             ExpectSheet "bend_radius", 1.0#
5883             ExpectSheet "k_factor", 0.44#
5884             ExpectSheet "thickness", 2.0#
        Case 52
5886             ExpectBound 0, -1, 0.0#
5887             ExpectBound 1, -1, 0.0#
5888             ExpectBound 2, -1, 0.0#
5889             ExpectBound 2, 1, 20.0#
5890             ExpectSheet "bend_radius", 1.0#
5891             ExpectSheet "k_factor", 0.44#
5892             ExpectSheet "thickness", 2.0#
        Case 53
5894             ExpectBound 0, -1, 0.0#
5895             ExpectBound 1, -1, 0.0#
5896             ExpectBound 2, -1, 0.0#
5897             ExpectBound 2, 1, 20.0#
5898             ExpectSheet "bend_radius", 1.0#
5899             ExpectSheet "k_factor", 0.44#
5900             ExpectSheet "thickness", 2.0#
        Case 54
5902             ExpectBound 0, -1, 0.0#
5903             ExpectBound 1, -1, 0.0#
5904             ExpectBound 2, -1, 0.0#
5905             ExpectBound 2, 1, 20.0#
5906             ExpectSheet "bend_radius", 1.0#
5907             ExpectSheet "k_factor", 0.44#
5908             ExpectSheet "thickness", 2.0#
        Case 55
5910             ExpectBound 0, -1, 0.0#
5911             ExpectBound 1, -1, 0.0#
5912             ExpectBound 2, -1, 0.0#
5913             ExpectBound 2, 1, 20.0#
5914             ExpectSheet "bend_radius", 1.0#
5915             ExpectSheet "k_factor", 0.44#
5916             ExpectSheet "thickness", 2.0#
        Case 56
5918             ExpectVolume 16970.8#
5919             ExpectSheet "bend_radius", 1.0#
5920             ExpectSheet "k_factor", 0.44#
5921             ExpectSheet "thickness", 2.0#
        Case 57
5923             ExpectVolume 17027.88#
5924             ExpectSheet "bend_radius", 1.0#
5925             ExpectSheet "k_factor", 0.44#
5926             ExpectSheet "thickness", 2.0#
        Case 61
5928             ExpectVolume 16970.8#
5929             ExpectSheet "bend_radius", 1.0#
5930             ExpectSheet "k_factor", 0.44#
5931             ExpectSheet "thickness", 2.0#
        Case 62
5933             ExpectSheet "bend_radius", 1.0#
5934             ExpectSheet "k_factor", 0.44#
5935             ExpectSheet "thickness", 2.0#
        Case 63
5937             ExpectBound 0, -1, 0.0#
5938             ExpectBound 1, -1, 0.0#
5939             ExpectBound 2, -1, 0.0#
5940             ExpectBound 2, 1, 20.0#
5941             ExpectSheet "bend_radius", 1.0#
5942             ExpectSheet "k_factor", 0.44#
5943             ExpectSheet "thickness", 2.0#
        Case 64
5945             ExpectVolume 15428.32#
5946             ExpectSheet "bend_radius", 1.0#
5947             ExpectSheet "k_factor", 0.44#
5948             ExpectSheet "thickness", 2.0#
        Case 65
5950             ExpectVolume 15428.32#
5951             ExpectSheet "bend_radius", 1.0#
5952             ExpectSheet "k_factor", 0.44#
5953             ExpectSheet "thickness", 2.0#
        Case 66
5955             ExpectVolume 15428.32#
5956             ExpectSheet "bend_radius", 1.0#
5957             ExpectSheet "k_factor", 0.44#
5958             ExpectSheet "thickness", 2.0#
        Case 67
5960             ExpectVolume 15428.32#
5961             ExpectSheet "bend_radius", 1.0#
5962             ExpectSheet "k_factor", 0.44#
5963             ExpectSheet "thickness", 2.0#
        Case 68
5965             ExpectVolume 11996.14#
5966             ExpectBound 0, -1, 0.0#
5967             ExpectBound 1, -1, 0.0#
5968             ExpectBound 2, -1, 0.0#
5969             ExpectBound 0, 1, 100.0#
5970             ExpectBound 1, 1, 60.0#
5971             ExpectBound 2, 1, 2.0#
5972             ExpectSheet "bend_radius", 1.0#
5973             ExpectSheet "k_factor", 0.44#
5974             ExpectSheet "thickness", 2.0#
        Case 69
5976             ExpectVolume 11989.27#
5977             ExpectBound 0, -1, 0.0#
5978             ExpectBound 1, -1, 0.0#
5979             ExpectBound 2, -1, 0.0#
5980             ExpectBound 0, 1, 100.0#
5981             ExpectBound 1, 1, 60.0#
5982             ExpectBound 2, 1, 2.0#
5983             ExpectSheet "bend_radius", 1.0#
5984             ExpectSheet "k_factor", 0.44#
5985             ExpectSheet "thickness", 2.0#
        Case 70
5987             ExpectVolume 11984.55#
5988             ExpectBound 0, -1, 0.0#
5989             ExpectBound 1, -1, 0.0#
5990             ExpectBound 2, -1, 0.0#
5991             ExpectBound 0, 1, 100.0#
5992             ExpectBound 1, 1, 60.0#
5993             ExpectBound 2, 1, 2.0#
5994             ExpectSheet "bend_radius", 1.0#
5995             ExpectSheet "k_factor", 0.44#
5996             ExpectSheet "thickness", 2.0#
        Case 71
5998             ExpectVolume 11943.45#
5999             ExpectBound 0, -1, 0.0#
6000             ExpectBound 1, -1, 0.0#
6001             ExpectBound 2, -1, 0.0#
6002             ExpectBound 0, 1, 100.0#
6003             ExpectBound 1, 1, 60.0#
6004             ExpectBound 2, 1, 2.0#
6005             ExpectSheet "bend_radius", 1.0#
6006             ExpectSheet "k_factor", 0.44#
6007             ExpectSheet "thickness", 2.0#
        Case 72
6009             ExpectVolume 11830.35#
6010             ExpectBound 0, -1, 0.0#
6011             ExpectBound 1, -1, 0.0#
6012             ExpectBound 2, -1, 0.0#
6013             ExpectBound 0, 1, 100.0#
6014             ExpectBound 1, 1, 60.0#
6015             ExpectBound 2, 1, 2.0#
6016             ExpectSheet "bend_radius", 1.0#
6017             ExpectSheet "k_factor", 0.44#
6018             ExpectSheet "thickness", 2.0#
        Case 73
6020             ExpectVolume 11660.71#
6021             ExpectBound 0, -1, 0.0#
6022             ExpectBound 1, -1, 0.0#
6023             ExpectBound 2, -1, 0.0#
6024             ExpectBound 0, 1, 100.0#
6025             ExpectBound 1, 1, 60.0#
6026             ExpectBound 2, 1, 2.0#
6027             ExpectSheet "bend_radius", 1.0#
6028             ExpectSheet "k_factor", 0.44#
6029             ExpectSheet "thickness", 2.0#
        Case 74
6031             ExpectVolume 11660.71#
6032             ExpectBound 0, -1, 0.0#
6033             ExpectBound 1, -1, 0.0#
6034             ExpectBound 2, -1, 0.0#
6035             ExpectBound 0, 1, 100.0#
6036             ExpectBound 1, 1, 60.0#
6037             ExpectBound 2, 1, 2.0#
6038             ExpectSheet "bend_radius", 1.0#
6039             ExpectSheet "k_factor", 0.44#
6040             ExpectSheet "thickness", 2.0#
        Case 140
6042             ExpectVolume 791.888#
6043             ExpectBound 0, -1, -11.0#
6044             ExpectBound 1, -1, -0.997#
6045             ExpectBound 2, -1, -11.0#
6046             ExpectBound 0, 1, 11.0#
6047             ExpectBound 1, 1, 20.997#
6048             ExpectBound 2, 1, 11.0#
        Case 141
6050             ExpectVolume 791.888#
6051             ExpectBound 0, -1, -11.0#
6052             ExpectBound 1, -1, -20.997#
6053             ExpectBound 2, -1, -11.0#
6054             ExpectBound 0, 1, 11.0#
6055             ExpectBound 1, 1, 0.997#
6056             ExpectBound 2, 1, 11.0#
        Case 142
6058             ExpectVolume 791.888#
6059             ExpectBound 0, -1, -11.0#
6060             ExpectBound 1, -1, -0.997#
6061             ExpectBound 2, -1, -11.0#
6062             ExpectBound 0, 1, 11.0#
6063             ExpectBound 1, 1, 20.997#
6064             ExpectBound 2, 1, 11.0#
        Case 143
6066             ExpectVolume 791.888#
6067             ExpectBound 0, -1, -11.0#
6068             ExpectBound 1, -1, -0.997#
6069             ExpectBound 2, -1, -11.0#
6070             ExpectBound 0, 1, 11.0#
6071             ExpectBound 1, 1, 20.997#
6072             ExpectBound 2, 1, 11.0#
        Case 144
6074             ExpectVolume 791.888#
6075             ExpectBound 0, -1, -11.0#
6076             ExpectBound 1, -1, -0.997#
6077             ExpectBound 2, -1, -11.0#
6078             ExpectBound 0, 1, 11.0#
6079             ExpectBound 1, 1, 20.997#
6080             ExpectBound 2, 1, 11.0#
        Case 145
6082             ExpectVolume 1580.51#
6083             ExpectBound 1, -1, -1.0#
6084             ExpectBound 1, 1, 1.0#
6085             ExpectSize 0, 57.023#
6086             ExpectSize 1, 2.0#
6087             ExpectSize 2, 59.512#
        Case 146
6089             ExpectBound 1, -1, -0.997#
6090             ExpectBound 1, 1, 20.998#
6091             ExpectSize 0, 28.173#
6092             ExpectSize 1, 21.995#
6093             ExpectSize 2, 28.612#
        Case 147
6095             ExpectBound 0, -1, -11.0#
6096             ExpectBound 1, -1, -0.997#
6097             ExpectBound 2, -1, -11.0#
6098             ExpectBound 0, 1, 11.0#
6099             ExpectBound 2, 1, 11.0#
        Case 148
6101             ExpectVolume 9608.63#
6102             ExpectBound 0, -1, 0.0#
6103             ExpectBound 1, -1, 0.0#
6104             ExpectBound 2, -1, 0.0#
6105             ExpectBound 0, 1, 40.0#
6106             ExpectBound 1, 1, 30.0#
6107             ExpectBound 2, 1, 30.0#
    End Select
6109     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
6113     Select Case index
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
6140     Select Case index
        Case 9
6142             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6143             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6144             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6145             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
6147             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6148             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6149             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6150             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 50
6152             If number = 1 Then CandidateName = "length-less-thickness"
6153             If number = 2 Then CandidateName = "profile-less-thickness"
6154             If number = 3 Then CandidateName = "offset-less-thickness"
6155             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
6157             If number = 1 Then CandidateName = "length-less-thickness"
6158             If number = 2 Then CandidateName = "profile-less-thickness"
6159             If number = 3 Then CandidateName = "offset-less-thickness"
6160             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
6162             If number = 1 Then CandidateName = "length-less-thickness"
6163             If number = 2 Then CandidateName = "profile-less-thickness"
6164             If number = 3 Then CandidateName = "offset-less-thickness"
6165             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
6167             If number = 1 Then CandidateName = "length-less-thickness"
6168             If number = 2 Then CandidateName = "profile-less-thickness"
6169             If number = 3 Then CandidateName = "offset-less-thickness"
6170             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
6172             If number = 1 Then CandidateName = "length-less-thickness"
6173             If number = 2 Then CandidateName = "profile-less-thickness"
6174             If number = 3 Then CandidateName = "offset-less-thickness"
6175             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
6177             If number = 1 Then CandidateName = "length-less-thickness"
6178             If number = 2 Then CandidateName = "profile-less-thickness"
6179             If number = 3 Then CandidateName = "offset-less-thickness"
6180             If number = 4 Then CandidateName = "unchanged-length"
        Case 56
6182             If number = 1 Then CandidateName = "reverse-false"
6183             If number = 2 Then CandidateName = "reverse-true"
6184             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6185             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 57
6187             If number = 1 Then CandidateName = "reverse-false"
6188             If number = 2 Then CandidateName = "reverse-true"
6189             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6190             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
6192             If number = 1 Then CandidateName = "reverse-false"
6193             If number = 2 Then CandidateName = "reverse-true"
6194             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6195             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
6197             If number = 1 Then CandidateName = "reverse-false"
6198             If number = 2 Then CandidateName = "reverse-true"
6199             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6200             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 63
6202             If number = 1 Then CandidateName = "length-less-thickness"
6203             If number = 2 Then CandidateName = "profile-less-thickness"
6204             If number = 3 Then CandidateName = "offset-less-thickness"
6205             If number = 4 Then CandidateName = "unchanged-length"
        Case 87
6207             If number = 1 Then CandidateName = "edge-distance-align1"
6208             If number = 2 Then CandidateName = "edge-distance-align2"
6209             If number = 3 Then CandidateName = "face-distance-align1"
6210             If number = 4 Then CandidateName = "face-distance-align2"
6211             If number = 5 Then CandidateName = "face-distance-flip"
        Case 140
6213             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6214             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6215             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6216             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6217             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6218             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6219             If number = 7 Then CandidateName = "edge-start-vertex"
6220             If number = 8 Then CandidateName = "curve-start-vertex"
6221             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 141
6223             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6224             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6225             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6226             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6227             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6228             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6229             If number = 7 Then CandidateName = "edge-start-vertex"
6230             If number = 8 Then CandidateName = "curve-start-vertex"
6231             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 142
6233             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6234             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6235             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6236             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6237             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6238             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6239             If number = 7 Then CandidateName = "edge-start-vertex"
6240             If number = 8 Then CandidateName = "curve-start-vertex"
6241             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 143
6243             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6244             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6245             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6246             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6247             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6248             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6249             If number = 7 Then CandidateName = "edge-start-vertex"
6250             If number = 8 Then CandidateName = "curve-start-vertex"
6251             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 144
6253             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6254             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6255             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6256             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6257             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6258             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6259             If number = 7 Then CandidateName = "edge-start-vertex"
6260             If number = 8 Then CandidateName = "curve-start-vertex"
6261             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 145
6263             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6264             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6265             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6266             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6267             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6268             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6269             If number = 7 Then CandidateName = "edge-start-vertex"
6270             If number = 8 Then CandidateName = "curve-start-vertex"
6271             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 146
6273             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6274             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6275             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6276             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6277             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6278             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6279             If number = 7 Then CandidateName = "edge-start-vertex"
6280             If number = 8 Then CandidateName = "curve-start-vertex"
6281             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 147
6283             If number = 1 Then CandidateName = "segments-only-height-pitch"
6284             If number = 2 Then CandidateName = "first-pitch-before-insert"
6285             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Sub PlacementChecks(ByVal index As Long)
6290     placementProblems = "": placementChecked = 0: placementSkipped = 0
6291     Select Case index
        Case 98
6293             RefreshComponents
6294             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6295             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 99
6297             RefreshComponents
6298             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6299             CheckPlacement "block2", Array(40.0#, 0.0#, 20.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#), True, True
        Case 100
6301             RefreshComponents
6302             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6303             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#), True, True
        Case 101
6305             RefreshComponents
6306             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6307             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6308             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 102
6310             RefreshComponents
6311             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6312             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6313             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 103
6315             RefreshComponents
6316             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6317             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6318             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 104
6320             RefreshComponents
6321             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6322             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6323             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 105
6325             RefreshComponents
6326             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6327             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6328             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6329             CheckPlacement "mid2/ring", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6330             CheckPlacement "mid2/pair/block", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6331             CheckPlacement "mid2/pair/pin", Array(80.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 106
6333             RefreshComponents
6334             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6335             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 107
6337             RefreshComponents
6338             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6339             CheckPlacement "block2", Array(5.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 108
6341             RefreshComponents
6342             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6343             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 109
6345             RefreshComponents
6346             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6347             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 110
6349             RefreshComponents
6350             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6351             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 111
6353             RefreshComponents
6354             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6355             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 112
6357             RefreshComponents
6358             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6359             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 113
6361             RefreshComponents
6362             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6363             CheckPlacement "block2", Array(20.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 114
6365             RefreshComponents
6366             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6367             CheckPlacement "block2", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 115
6369             RefreshComponents
6370             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6371             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 116
6373             RefreshComponents
6374             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6375             CheckPlacement "block", Array(0.0#, 0.0#, 35.0#), Array(0.707107#, -0.707107#, 0.0#, 0.707107#, 0.707107#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 117
6377             RefreshComponents
6378             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6379             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 118
6381             RefreshComponents
6382             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6383             CheckPlacement "block2", Array(15.0#, 5.0#, 10.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 119
6385             RefreshComponents
6386             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6387             CheckPlacement "block2", Array(20.0#, -20.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 120
6389             RefreshComponents
6390             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6391             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 121
6393             RefreshComponents
6394             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6395             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#), True, False
        Case 122
6397             RefreshComponents
6398             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6399             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(0.707107#, 0.0#, 0.707107#, 0.0#, 1.0#, 0.0#, -0.707107#, 0.0#, 0.707107#), True, False
        Case 134
6401             RefreshComponents
6402             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6403             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6404             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 135
6406             RefreshComponents
6407             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6408             placementSkipped = placementSkipped + 1
6409             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 136
6411             RefreshComponents
6412             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6413             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6414             placementSkipped = placementSkipped + 1
        Case 137
6416             RefreshComponents
6417             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6418             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6419             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
    End Select
6421     FinishPlacements
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
6425     Select Case index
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
6580     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
6584     Select Case index
        Case 149: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
6590     Select Case index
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
6667             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6668             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
6670             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6671             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
6673             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6674             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
6676             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6677             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
6679             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6680             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
6682             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6683             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
6685             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6686             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6688             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6689             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6691             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6692             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6694             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6695             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6697             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6698             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 86
6700             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6701             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6703             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6704             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6706             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6707             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6709             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6710             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 90
6712             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6713             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6715             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6716             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6718             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6719             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6721             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6722             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6724             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6725             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6727             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6728             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6730             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6731             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
6733             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6734             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 98
6736             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6737             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 99
6739             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6740             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 100
6742             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6743             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 101
6745             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6746             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6747             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 102
6749             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6750             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6751             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 103
6753             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6754             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6755             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 104
6757             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6758             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6759             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 105
6761             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6762             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6763             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 106
6765             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6766             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 107
6768             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6769             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 108
6771             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6772             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 109
6774             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6775             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 110
6777             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6778             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 111
6780             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6781             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 112
6783             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6784             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 113
6786             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6787             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 114
6789             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6790             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 115
6792             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6793             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 116
6795             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6796             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 117
6798             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6799             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 118
6801             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6802             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 119
6804             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6805             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 120
6807             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6808             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 121
6810             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6811             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 122
6813             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6814             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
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
6827             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6828             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6829             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 135
6831             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6832             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6833             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 136
6835             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6836             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6837             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 137
6839             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6840             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6841             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
6854             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6859     Select Case index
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
6921     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6924     doc.ClearSelection2 True
6925     StartSketch "XY", Nothing, 0.0#
6926     p = LocalPoint(0.0#, 0.0#, 0.0#)
6927     q = p
6928     p(0) = p(0) - 0.01#
6929     p(1) = p(1) - 0.015#
6930     q(0) = q(0) + 0.01#
6931     q(1) = q(1) + 0.015#
6932     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6933     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6935     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6936     EndEntity
6937     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6938     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6939     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6941     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6943     doc.SketchManager.InsertSketch True
6944     Set feature = NewestFeature()
6945     Remember "0", feature
6946     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6949     doc.ClearSelection2 True
6950     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6952     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6954     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6955     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6963     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6966     doc.ClearSelection2 True
6967     StartSketch "XY", Nothing, 0.0#
6968     p = LocalPoint(0.0#, 0.0#, 0.0#)
6969     q = p
6970     p(0) = p(0) - 0.01#
6971     p(1) = p(1) - 0.015#
6972     q(0) = q(0) + 0.01#
6973     q(1) = q(1) + 0.015#
6974     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6975     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6977     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6978     EndEntity
6979     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6980     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6981     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6983     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6985     doc.SketchManager.InsertSketch True
6986     Set feature = NewestFeature()
6987     Remember "0", feature
6988     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6991     doc.ClearSelection2 True
6992     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6994     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6996     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6997     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7006     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7009     doc.ClearSelection2 True
7010     StartSketch "XZ", Nothing, 0.0#
7011     p = LocalPoint(0.02#, 0.0#, 0.0#)
7012     q = LocalPoint(0.03#, 0.0#, 0.04#)
7013     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7014     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7016     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7017     EndEntity
7018     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7019     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7020     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7022     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7024     doc.SketchManager.InsertSketch True
7025     Set feature = NewestFeature()
7026     Remember "0", feature
7027     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7030     doc.ClearSelection2 True
7031     Set feature = Ref("last")
7032     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7034     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7036     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7038     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7040     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7041     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7050     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7053     doc.ClearSelection2 True
7054     StartSketch "XZ", Nothing, 0.0#
7055     p = LocalPoint(0.02#, 0.0#, 0.0#)
7056     q = LocalPoint(0.03#, 0.0#, 0.04#)
7057     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7058     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7060     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7061     EndEntity
7062     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7063     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7064     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7066     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7068     doc.SketchManager.InsertSketch True
7069     Set feature = NewestFeature()
7070     Remember "0", feature
7071     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7074     doc.ClearSelection2 True
7075     Set feature = Ref("last")
7076     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7078     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7080     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7082     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7084     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7085     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7094     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7097     doc.ClearSelection2 True
7098     StartSketch "XY", Nothing, 0.0#
7099     p = LocalPoint(0.0#, 0.0#, 0.0#)
7100     q = p
7101     p(0) = p(0) - 0.01#
7102     p(1) = p(1) - 0.015#
7103     q(0) = q(0) + 0.01#
7104     q(1) = q(1) + 0.015#
7105     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7106     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7108     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7109     EndEntity
7110     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7111     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7112     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7116     doc.SketchManager.InsertSketch True
7117     Set feature = NewestFeature()
7118     Remember "0", feature
7119     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7122     doc.ClearSelection2 True
7123     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7125     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7127     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7128     Remember "1", feature
7129     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7132     doc.ClearSelection2 True
7133     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
7134     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7136     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7137     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7146     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7149     doc.ClearSelection2 True
7150     StartSketch "XY", Nothing, 0.0#
7151     p = LocalPoint(0.0#, 0.0#, 0.0#)
7152     q = p
7153     p(0) = p(0) - 0.01#
7154     p(1) = p(1) - 0.015#
7155     q(0) = q(0) + 0.01#
7156     q(1) = q(1) + 0.015#
7157     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7158     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7160     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7161     EndEntity
7162     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7163     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7164     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7168     doc.SketchManager.InsertSketch True
7169     Set feature = NewestFeature()
7170     Remember "0", feature
7171     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7174     doc.ClearSelection2 True
7175     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7177     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7179     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7180     Remember "1", feature
7181     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7184     doc.ClearSelection2 True
7185     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
7186     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7188     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
7189     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7197     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7200     doc.ClearSelection2 True
7201     StartSketch "XY", Nothing, 0.0#
7202     p = LocalPoint(0.0#, 0.0#, 0.0#)
7203     q = p
7204     p(0) = p(0) - 0.01#
7205     p(1) = p(1) - 0.015#
7206     q(0) = q(0) + 0.01#
7207     q(1) = q(1) + 0.015#
7208     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7209     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7211     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7212     EndEntity
7213     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7214     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7215     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7217     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7219     doc.SketchManager.InsertSketch True
7220     Set feature = NewestFeature()
7221     Remember "0", feature
7222     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7225     doc.ClearSelection2 True
7226     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7228     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7230     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7231     Remember "1", feature
7232     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
7233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7235     doc.ClearSelection2 True
7236     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7238     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7239     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7240     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7248     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7251     doc.ClearSelection2 True
7252     StartSketch "XY", Nothing, 0.0#
7253     p = LocalPoint(0.0#, 0.0#, 0.0#)
7254     q = p
7255     p(0) = p(0) - 0.01#
7256     p(1) = p(1) - 0.015#
7257     q(0) = q(0) + 0.01#
7258     q(1) = q(1) + 0.015#
7259     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7260     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7262     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7263     EndEntity
7264     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7265     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7266     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7270     doc.SketchManager.InsertSketch True
7271     Set feature = NewestFeature()
7272     Remember "0", feature
7273     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7276     doc.ClearSelection2 True
7277     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7279     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7281     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7282     Remember "1", feature
7283     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
7284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7286     doc.ClearSelection2 True
7287     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7289     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7290     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7291     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7299     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7302     doc.ClearSelection2 True
7303     StartSketch "XY", Nothing, 0.0#
7304     p = LocalPoint(0.0#, 0.0#, 0.0#)
7305     q = p
7306     p(0) = p(0) - 0.01#
7307     p(1) = p(1) - 0.015#
7308     q(0) = q(0) + 0.01#
7309     q(1) = q(1) + 0.015#
7310     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7311     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7313     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7314     EndEntity
7315     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7316     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7317     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7321     doc.SketchManager.InsertSketch True
7322     Set feature = NewestFeature()
7323     Remember "0", feature
7324     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7327     doc.ClearSelection2 True
7328     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7330     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7332     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7333     Remember "1", feature
7334     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
7335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7337     doc.ClearSelection2 True
7338     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
7339     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7341     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7342     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7343     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
7353     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7356     doc.ClearSelection2 True
7357     StartSketch "XY", Nothing, 0.0#
7358     p = LocalPoint(0.0#, 0.0#, 0.0#)
7359     q = p
7360     p(0) = p(0) - 0.01#
7361     p(1) = p(1) - 0.015#
7362     q(0) = q(0) + 0.01#
7363     q(1) = q(1) + 0.015#
7364     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7365     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7367     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7368     EndEntity
7369     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7370     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7371     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7375     doc.SketchManager.InsertSketch True
7376     Set feature = NewestFeature()
7377     Remember "0", feature
7378     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7381     doc.ClearSelection2 True
7382     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7384     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7386     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7387     Remember "1", feature
7388     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
7389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7391     doc.ClearSelection2 True
7392     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
7393     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
7394     If Not IsFilletCandidate(probeCandidate) Then
7395         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
7396         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7398         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
7399         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
7400         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
7402         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
7404     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
7405     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
7415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7418     doc.ClearSelection2 True
7419     StartSketch "XY", Nothing, 0.0#
7420     p = LocalPoint(0.0#, 0.0#, 0.0#)
7421     q = p
7422     p(0) = p(0) - 0.01#
7423     p(1) = p(1) - 0.015#
7424     q(0) = q(0) + 0.01#
7425     q(1) = q(1) + 0.015#
7426     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7427     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7429     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7430     EndEntity
7431     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7432     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7433     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7437     doc.SketchManager.InsertSketch True
7438     Set feature = NewestFeature()
7439     Remember "0", feature
7440     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7443     doc.ClearSelection2 True
7444     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7446     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7448     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7449     Remember "1", feature
7450     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
7451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7453     doc.ClearSelection2 True
7454     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
7455     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
7456     If Not IsFilletCandidate(probeCandidate) Then
7457         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
7458         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7460         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
7461         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
7462         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
7464         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
7466     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
7467     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7475     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7478     doc.ClearSelection2 True
7479     StartSketch "XY", Nothing, 0.0#
7480     p = LocalPoint(0.0#, 0.0#, 0.0#)
7481     q = p
7482     p(0) = p(0) - 0.01#
7483     p(1) = p(1) - 0.015#
7484     q(0) = q(0) + 0.01#
7485     q(1) = q(1) + 0.015#
7486     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7487     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7489     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7490     EndEntity
7491     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7492     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7493     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7495     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7497     doc.SketchManager.InsertSketch True
7498     Set feature = NewestFeature()
7499     Remember "0", feature
7500     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7503     doc.ClearSelection2 True
7504     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7506     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7508     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7509     Remember "1", feature
7510     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
7511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7513     doc.ClearSelection2 True
7514     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7516     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
7517     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7518     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7526     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7529     doc.ClearSelection2 True
7530     StartSketch "XY", Nothing, 0.0#
7531     p = LocalPoint(0.0#, 0.0#, 0.0#)
7532     q = p
7533     p(0) = p(0) - 0.01#
7534     p(1) = p(1) - 0.015#
7535     q(0) = q(0) + 0.01#
7536     q(1) = q(1) + 0.015#
7537     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7538     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7540     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7541     EndEntity
7542     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7543     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7544     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7546     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7548     doc.SketchManager.InsertSketch True
7549     Set feature = NewestFeature()
7550     Remember "0", feature
7551     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7554     doc.ClearSelection2 True
7555     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7557     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7559     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7560     Remember "1", feature
7561     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
7562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7564     doc.ClearSelection2 True
7565     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7567     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
7568     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7569     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7577     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7580     doc.ClearSelection2 True
7581     StartSketch "XY", Nothing, 0.0#
7582     p = LocalPoint(0.0#, 0.0#, 0.0#)
7583     q = p
7584     p(0) = p(0) - 0.01#
7585     p(1) = p(1) - 0.015#
7586     q(0) = q(0) + 0.01#
7587     q(1) = q(1) + 0.015#
7588     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7589     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7591     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7592     EndEntity
7593     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7594     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7595     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7597     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7599     doc.SketchManager.InsertSketch True
7600     Set feature = NewestFeature()
7601     Remember "0", feature
7602     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7605     doc.ClearSelection2 True
7606     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7608     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7610     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7611     Remember "1", feature
7612     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
7613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7615     doc.ClearSelection2 True
7616     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
7617     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7619     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
7620     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7621     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7629     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7632     doc.ClearSelection2 True
7633     StartSketch "XY", Nothing, 0.0#
7634     p = LocalPoint(0.0#, 0.0#, 0.0#)
7635     q = p
7636     p(0) = p(0) - 0.01#
7637     p(1) = p(1) - 0.015#
7638     q(0) = q(0) + 0.01#
7639     q(1) = q(1) + 0.015#
7640     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7641     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7643     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7644     EndEntity
7645     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7646     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7647     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7649     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7651     doc.SketchManager.InsertSketch True
7652     Set feature = NewestFeature()
7653     Remember "0", feature
7654     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7657     doc.ClearSelection2 True
7658     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7660     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7662     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7663     Remember "1", feature
7664     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
7665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7667     doc.ClearSelection2 True
7668     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
7669     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7671     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
7672     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7673     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7681     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7684     doc.ClearSelection2 True
7685     StartSketch "XY", Nothing, 0.0#
7686     p = LocalPoint(0.0#, 0.0#, 0.0#)
7687     q = p
7688     p(0) = p(0) - 0.01#
7689     p(1) = p(1) - 0.015#
7690     q(0) = q(0) + 0.01#
7691     q(1) = q(1) + 0.015#
7692     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7693     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7695     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7696     EndEntity
7697     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7698     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7699     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7701     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7703     doc.SketchManager.InsertSketch True
7704     Set feature = NewestFeature()
7705     Remember "0", feature
7706     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7709     doc.ClearSelection2 True
7710     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7712     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7714     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7715     Remember "1", feature
7716     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7719     doc.ClearSelection2 True
7720     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
7721     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7722     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7730     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7733     doc.ClearSelection2 True
7734     StartSketch "XY", Nothing, 0.0#
7735     p = LocalPoint(0.0#, 0.0#, 0.0#)
7736     q = p
7737     p(0) = p(0) - 0.01#
7738     p(1) = p(1) - 0.015#
7739     q(0) = q(0) + 0.01#
7740     q(1) = q(1) + 0.015#
7741     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7742     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7744     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7745     EndEntity
7746     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7747     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7748     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7750     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7752     doc.SketchManager.InsertSketch True
7753     Set feature = NewestFeature()
7754     Remember "0", feature
7755     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7758     doc.ClearSelection2 True
7759     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7761     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7763     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7764     Remember "1", feature
7765     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7768     doc.ClearSelection2 True
7769     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
7770     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7771     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7782     doc.ClearSelection2 True
7783     StartSketch "XY", Nothing, 0.0#
7784     p = LocalPoint(0.0#, 0.0#, 0.0#)
7785     q = p
7786     p(0) = p(0) - 0.01#
7787     p(1) = p(1) - 0.015#
7788     q(0) = q(0) + 0.01#
7789     q(1) = q(1) + 0.015#
7790     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7791     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7793     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7794     EndEntity
7795     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7796     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7797     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7799     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7801     doc.SketchManager.InsertSketch True
7802     Set feature = NewestFeature()
7803     Remember "0", feature
7804     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7807     doc.ClearSelection2 True
7808     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7810     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7812     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7813     Remember "1", feature
7814     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
7815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7817     doc.ClearSelection2 True
7818     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7820     doc.InsertFeatureShell 0.0015#, False
7821     Set feature = NewestFeature()
7822     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7824     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7825     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7836     doc.ClearSelection2 True
7837     StartSketch "XY", Nothing, 0.0#
7838     p = LocalPoint(0.0#, 0.0#, 0.0#)
7839     q = p
7840     p(0) = p(0) - 0.01#
7841     p(1) = p(1) - 0.015#
7842     q(0) = q(0) + 0.01#
7843     q(1) = q(1) + 0.015#
7844     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7845     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7847     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7848     EndEntity
7849     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7850     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7851     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7853     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7855     doc.SketchManager.InsertSketch True
7856     Set feature = NewestFeature()
7857     Remember "0", feature
7858     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7861     doc.ClearSelection2 True
7862     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7864     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7866     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7867     Remember "1", feature
7868     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7874     doc.InsertFeatureShell 0.002#, False
7875     Set feature = NewestFeature()
7876     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7878     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7879     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7890     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7893     doc.ClearSelection2 True
7894     StartSketch "XY", Nothing, 0.0#
7895     p = LocalPoint(0.0#, 0.0#, 0.0#)
7896     q = LocalPoint(0.06#, 0.04#, 0.0#)
7897     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7898     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7900     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7901     EndEntity
7902     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7903     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7904     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7908     doc.SketchManager.InsertSketch True
7909     Set feature = NewestFeature()
7910     Remember "0", feature
7911     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7914     doc.ClearSelection2 True
7915     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7917     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7919     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7920     Remember "1", feature
7921     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7924     doc.ClearSelection2 True
7925     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7926     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7928     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7929     Remember "hole", feature
7930     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7933     doc.ClearSelection2 True
7934     Set axis1 = WorldAxis(1, 0, 0)
7935     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7937     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7939     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7941     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7942     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7944     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7946     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7947     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7958     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7961     doc.ClearSelection2 True
7962     StartSketch "XY", Nothing, 0.0#
7963     p = LocalPoint(0.0#, 0.0#, 0.0#)
7964     q = LocalPoint(0.06#, 0.04#, 0.0#)
7965     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7966     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7968     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7969     EndEntity
7970     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7971     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7972     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7974     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7976     doc.SketchManager.InsertSketch True
7977     Set feature = NewestFeature()
7978     Remember "0", feature
7979     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7982     doc.ClearSelection2 True
7983     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7985     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7987     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7988     Remember "1", feature
7989     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7992     doc.ClearSelection2 True
7993     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7994     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7996     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7997     Remember "hole", feature
7998     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8001     doc.ClearSelection2 True
8002     Set axis1 = WorldAxis(1, 0, 0)
8003     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8007     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8009     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8010     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8012     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8014     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
8015     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8024     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8027     doc.ClearSelection2 True
8028     StartSketch "XY", Nothing, 0.0#
8029     p = LocalPoint(0.0#, 0.0#, 0.0#)
8030     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8031     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8033     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8034     EndEntity
8035     Require segment, "Sketch entity creation failed"
8036     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8038     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8040     doc.SketchManager.InsertSketch True
8041     Set feature = NewestFeature()
8042     Remember "0", feature
8043     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8046     doc.ClearSelection2 True
8047     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8049     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8051     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8052     Remember "1", feature
8053     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8058     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8060     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8061     Remember "hole", feature
8062     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8065     doc.ClearSelection2 True
8066     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8068     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8070     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8071     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8073     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8075     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
8076     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8085     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8088     doc.ClearSelection2 True
8089     StartSketch "XY", Nothing, 0.0#
8090     p = LocalPoint(0.0#, 0.0#, 0.0#)
8091     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8092     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8094     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8095     EndEntity
8096     Require segment, "Sketch entity creation failed"
8097     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8099     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8101     doc.SketchManager.InsertSketch True
8102     Set feature = NewestFeature()
8103     Remember "0", feature
8104     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8107     doc.ClearSelection2 True
8108     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8110     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8112     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8113     Remember "1", feature
8114     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8117     doc.ClearSelection2 True
8118     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8119     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8121     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8122     Remember "hole", feature
8123     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8126     doc.ClearSelection2 True
8127     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8129     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8131     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8132     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8134     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8136     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
8137     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8145     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8148     doc.ClearSelection2 True
8149     StartSketch "XY", Nothing, 0.0#
8150     p = LocalPoint(0.0#, 0.0#, 0.0#)
8151     q = p
8152     p(0) = p(0) - 0.01#
8153     p(1) = p(1) - 0.015#
8154     q(0) = q(0) + 0.01#
8155     q(1) = q(1) + 0.015#
8156     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8157     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8159     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8160     EndEntity
8161     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8162     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8163     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8167     doc.SketchManager.InsertSketch True
8168     Set feature = NewestFeature()
8169     Remember "0", feature
8170     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8173     doc.ClearSelection2 True
8174     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8176     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8178     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8179     Remember "1", feature
8180     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
8181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8183     doc.ClearSelection2 True
8184     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
8185     p = LocalPoint(0.0#, 0.015#, 0.005#)
8186     q = p
8187     p(0) = p(0) - 0.0025#
8188     p(1) = p(1) - 0.0025#
8189     q(0) = q(0) + 0.0025#
8190     q(1) = q(1) + 0.0025#
8191     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8195     EndEntity
8196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8202     doc.SketchManager.InsertSketch True
8203     Set feature = NewestFeature()
8204     Remember "boss_profile", feature
8205     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
8206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8208     doc.ClearSelection2 True
8209     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8211     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8213     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
8214     Remember "boss", feature
8215     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
8216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8218     doc.ClearSelection2 True
8219     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
8221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8223     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8224     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8226     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8228     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8229     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8237     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8240     doc.ClearSelection2 True
8241     StartSketch "XY", Nothing, 0.0#
8242     p = LocalPoint(0.0#, 0.0#, 0.0#)
8243     q = p
8244     p(0) = p(0) - 0.01#
8245     p(1) = p(1) - 0.015#
8246     q(0) = q(0) + 0.01#
8247     q(1) = q(1) + 0.015#
8248     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8249     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8251     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8252     EndEntity
8253     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8254     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8255     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8257     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8259     doc.SketchManager.InsertSketch True
8260     Set feature = NewestFeature()
8261     Remember "0", feature
8262     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8265     doc.ClearSelection2 True
8266     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8268     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8270     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8271     Remember "1", feature
8272     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
8273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8275     doc.ClearSelection2 True
8276     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
8277     p = LocalPoint(0.0#, 0.015#, 0.005#)
8278     q = p
8279     p(0) = p(0) - 0.003#
8280     p(1) = p(1) - 0.0025#
8281     q(0) = q(0) + 0.003#
8282     q(1) = q(1) + 0.0025#
8283     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8284     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8286     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8287     EndEntity
8288     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8289     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8290     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8292     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8294     doc.SketchManager.InsertSketch True
8295     Set feature = NewestFeature()
8296     Remember "boss_profile", feature
8297     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
8298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8300     doc.ClearSelection2 True
8301     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8303     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8305     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
8306     Remember "boss", feature
8307     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
8308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8310     doc.ClearSelection2 True
8311     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
8313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8315     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8316     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8318     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8320     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8321     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
8330     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
8331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8333     doc.ClearSelection2 True
8334     StartSketch "XY", Nothing, 0.0#
8335     p = LocalPoint(0.0#, 0.0#, 0.0#)
8336     q = LocalPoint(0.03#, 0.0#, 0.0#)
8337     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8338     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8340     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8341     EndEntity
8342     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8344     segment.ConstructionGeometry = False
8345     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8346     p = LocalPoint(0.03#, 0.0#, 0.0#)
8347     q = LocalPoint(0.04#, 0.01#, 0.0#)
8348     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
8349     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
8350     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
8352     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
8353     EndEntity
8354     Require segment, "Sketch entity creation failed"
8355     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
8356     p = LocalPoint(0.04#, 0.01#, 0.0#)
8357     q = LocalPoint(0.04#, 0.03#, 0.0#)
8358     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8359     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8361     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8362     EndEntity
8363     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8365     segment.ConstructionGeometry = False
8366     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8368     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8370     doc.SketchManager.InsertSketch True
8371     Set feature = NewestFeature()
8372     Remember "path", feature
8373     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8376     doc.ClearSelection2 True
8377     StartSketch "YZ", Nothing, 0.0#
8378     p = LocalPoint(0.0#, 0.0#, 0.0#)
8379     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.002#))
8380     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8382     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
8383     EndEntity
8384     Require segment, "Sketch entity creation failed"
8385     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8387     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8389     doc.SketchManager.InsertSketch True
8390     Set feature = NewestFeature()
8391     Remember "profile", feature
8392     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8395     doc.ClearSelection2 True
8396     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8398     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8399     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8401     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8403     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8404     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
8413     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
8414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8416     doc.ClearSelection2 True
8417     StartSketch "XY", Nothing, 0.0#
8418     p = LocalPoint(0.0#, 0.0#, 0.0#)
8419     q = LocalPoint(0.03#, 0.0#, 0.0#)
8420     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8421     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8423     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8424     EndEntity
8425     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8427     segment.ConstructionGeometry = False
8428     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8429     p = LocalPoint(0.03#, 0.0#, 0.0#)
8430     q = LocalPoint(0.04#, 0.01#, 0.0#)
8431     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
8432     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
8433     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
8435     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
8436     EndEntity
8437     Require segment, "Sketch entity creation failed"
8438     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
8439     p = LocalPoint(0.04#, 0.01#, 0.0#)
8440     q = LocalPoint(0.04#, 0.03#, 0.0#)
8441     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8442     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8444     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8445     EndEntity
8446     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8448     segment.ConstructionGeometry = False
8449     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8451     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8453     doc.SketchManager.InsertSketch True
8454     Set feature = NewestFeature()
8455     Remember "path", feature
8456     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8459     doc.ClearSelection2 True
8460     StartSketch "YZ", Nothing, 0.0#
8461     p = LocalPoint(0.0#, 0.0#, 0.0#)
8462     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
8463     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8465     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8466     EndEntity
8467     Require segment, "Sketch entity creation failed"
8468     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8470     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8472     doc.SketchManager.InsertSketch True
8473     Set feature = NewestFeature()
8474     Remember "profile", feature
8475     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8478     doc.ClearSelection2 True
8479     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8481     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8482     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8484     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8486     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8487     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8496     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
8497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8499     doc.ClearSelection2 True
8500     StartSketch "XY", Nothing, 0.0#
8501     p = LocalPoint(0.0#, 0.0#, 0.0#)
8502     q = p
8503     p(0) = p(0) - 0.01#
8504     p(1) = p(1) - 0.01#
8505     q(0) = q(0) + 0.01#
8506     q(1) = q(1) + 0.01#
8507     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8508     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8510     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8511     EndEntity
8512     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8513     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8514     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8516     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8518     doc.SketchManager.InsertSketch True
8519     Set feature = NewestFeature()
8520     Remember "bottom", feature
8521     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
8522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8524     doc.ClearSelection2 True
8525     StartSketch "XY", Nothing, 0.03#
8526     p = LocalPoint(0.0#, 0.0#, 0.03#)
8527     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8528     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8530     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8531     EndEntity
8532     Require segment, "Sketch entity creation failed"
8533     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8535     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8537     doc.SketchManager.InsertSketch True
8538     Set feature = NewestFeature()
8539     Remember "top", feature
8540     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
8541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8543     doc.ClearSelection2 True
8544     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8546     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
8547     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8549     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
8551     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
8552     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8561     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
8562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8564     doc.ClearSelection2 True
8565     StartSketch "XY", Nothing, 0.0#
8566     p = LocalPoint(0.0#, 0.0#, 0.0#)
8567     q = p
8568     p(0) = p(0) - 0.01#
8569     p(1) = p(1) - 0.01#
8570     q(0) = q(0) + 0.01#
8571     q(1) = q(1) + 0.01#
8572     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8573     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8575     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8576     EndEntity
8577     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8578     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8579     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8581     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8583     doc.SketchManager.InsertSketch True
8584     Set feature = NewestFeature()
8585     Remember "bottom", feature
8586     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
8587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8589     doc.ClearSelection2 True
8590     StartSketch "XY", Nothing, 0.04#
8591     p = LocalPoint(0.0#, 0.0#, 0.04#)
8592     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8593     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8595     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8596     EndEntity
8597     Require segment, "Sketch entity creation failed"
8598     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8602     doc.SketchManager.InsertSketch True
8603     Set feature = NewestFeature()
8604     Remember "top", feature
8605     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
8606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8608     doc.ClearSelection2 True
8609     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8611     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
8612     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8614     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
8616     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
8617     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
8626     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
8627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8629     doc.ClearSelection2 True
8630     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
8632     Set feature = doc.FirstFeature()
8633     Remember "0", feature
8634     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
8635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8637     doc.ClearSelection2 True
8638     StartSketch "XY", Nothing, 0.0#
8639     p = LocalPoint(0.0#, 0.0#, 0.0#)
8640     q = p
8641     p(0) = p(0) - 0.01#
8642     p(1) = p(1) - 0.015#
8643     q(0) = q(0) + 0.01#
8644     q(1) = q(1) + 0.015#
8645     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8649     EndEntity
8650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8652     Set widthDimension = lastDimension
8653     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8657     doc.SketchManager.InsertSketch True
8658     Set feature = NewestFeature()
8659     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
8660     Set widthDimension = Nothing
8661     Remember "1", feature
8662     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8665     doc.ClearSelection2 True
8666     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8668     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8670     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8671     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
8673     Set display = feature.GetFirstDisplayDimension()
8674     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
8676     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
8677     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
8686     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
8687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8689     doc.ClearSelection2 True
8690     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
8692     Set feature = doc.FirstFeature()
8693     Remember "0", feature
8694     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
8695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8697     doc.ClearSelection2 True
8698     StartSketch "XY", Nothing, 0.0#
8699     p = LocalPoint(0.0#, 0.0#, 0.0#)
8700     q = p
8701     p(0) = p(0) - 0.0125#
8702     p(1) = p(1) - 0.015#
8703     q(0) = q(0) + 0.0125#
8704     q(1) = q(1) + 0.015#
8705     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8706     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8708     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8709     EndEntity
8710     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8711     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8712     Set widthDimension = lastDimension
8713     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8715     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8717     doc.SketchManager.InsertSketch True
8718     Set feature = NewestFeature()
8719     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
8720     Set widthDimension = Nothing
8721     Remember "1", feature
8722     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8725     doc.ClearSelection2 True
8726     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8728     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8730     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8731     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
8733     Set display = feature.GetFirstDisplayDimension()
8734     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
8736     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
8737     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8744     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
8745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8747     doc.ClearSelection2 True
8748     StartSketch "XY", Nothing, 0.015#
8749     p = LocalPoint(0.0#, 0.0#, 0.015#)
8750     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8751     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8753     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8754     EndEntity
8755     Require segment, "Sketch entity creation failed"
8756     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8760     doc.SketchManager.InsertSketch True
8761     Set feature = NewestFeature()
8762     Remember "0", feature
8763     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8766     doc.ClearSelection2 True
8767     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8769     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8771     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8772     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
8780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8782     doc.ClearSelection2 True
8783     StartSketch "XY", Nothing, 0.02#
8784     p = LocalPoint(0.0#, 0.0#, 0.02#)
8785     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8786     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8788     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8789     EndEntity
8790     Require segment, "Sketch entity creation failed"
8791     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8793     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8795     doc.SketchManager.InsertSketch True
8796     Set feature = NewestFeature()
8797     Remember "0", feature
8798     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8801     doc.ClearSelection2 True
8802     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8804     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8806     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8807     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8815     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8818     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8820     doc.SketchManager.Insert3DSketch True
8821     p = Array(0.0#, 0.0#, 0.0#)
8822     q = Array(0.02#, 0.0#, 0.0#)
8823     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8824     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8826     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8827     EndEntity
8828     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8830     segment.ConstructionGeometry = False
8831     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8832     p = Array(0.02#, 0.0#, 0.0#)
8833     q = Array(0.02#, 0.02#, 0.01#)
8834     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8835     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8837     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8838     EndEntity
8839     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8841     segment.ConstructionGeometry = False
8842     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8844     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8846     doc.SketchManager.Insert3DSketch True
8847     Set feature = NewestFeature()
8848     Remember "path", feature
8849     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8852     doc.ClearSelection2 True
8853     StartSketch "YZ", Nothing, 0.0#
8854     p = LocalPoint(0.0#, 0.0#, 0.0#)
8855     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8856     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8858     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8859     EndEntity
8860     Require segment, "Sketch entity creation failed"
8861     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8865     doc.SketchManager.InsertSketch True
8866     Set feature = NewestFeature()
8867     Remember "profile", feature
8868     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8871     doc.ClearSelection2 True
8872     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8874     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8875     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8877     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8879     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8880     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8888     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8891     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8893     doc.SketchManager.Insert3DSketch True
8894     p = Array(0.0#, 0.0#, 0.0#)
8895     q = Array(0.02#, 0.0#, 0.0#)
8896     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8897     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8899     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8900     EndEntity
8901     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8903     segment.ConstructionGeometry = False
8904     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8905     p = Array(0.02#, 0.0#, 0.0#)
8906     q = Array(0.02#, 0.02#, 0.015#)
8907     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8908     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8910     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8911     EndEntity
8912     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8914     segment.ConstructionGeometry = False
8915     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8917     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8919     doc.SketchManager.Insert3DSketch True
8920     Set feature = NewestFeature()
8921     Remember "path", feature
8922     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8925     doc.ClearSelection2 True
8926     StartSketch "YZ", Nothing, 0.0#
8927     p = LocalPoint(0.0#, 0.0#, 0.0#)
8928     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8929     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8931     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8932     EndEntity
8933     Require segment, "Sketch entity creation failed"
8934     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8936     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8938     doc.SketchManager.InsertSketch True
8939     Set feature = NewestFeature()
8940     Remember "profile", feature
8941     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8944     doc.ClearSelection2 True
8945     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8947     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8948     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8950     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8952     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8953     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8962     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8965     doc.ClearSelection2 True
8966     StartSketch "XY", Nothing, 0.0#
8967     p = LocalPoint(0.0#, 0.0#, 0.0#)
8968     q = p
8969     p(0) = p(0) - 0.01#
8970     p(1) = p(1) - 0.015#
8971     q(0) = q(0) + 0.01#
8972     q(1) = q(1) + 0.015#
8973     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8974     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8976     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8977     EndEntity
8978     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8979     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8980     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8982     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8984     doc.SketchManager.InsertSketch True
8985     Set feature = NewestFeature()
8986     Remember "0", feature
8987     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8990     doc.ClearSelection2 True
8991     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8993     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8995     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8996     Remember "1", feature
8997     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9000     doc.ClearSelection2 True
9001     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9003     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9005     doc.GraphicsRedraw2
9006     Set feature = lastFeature
9007     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9016     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
9020     StartSketch "XY", Nothing, 0.0#
9021     p = LocalPoint(0.0#, 0.0#, 0.0#)
9022     q = p
9023     p(0) = p(0) - 0.01#
9024     p(1) = p(1) - 0.015#
9025     q(0) = q(0) + 0.01#
9026     q(1) = q(1) + 0.015#
9027     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9028     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9030     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9031     EndEntity
9032     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9033     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9034     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9036     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9038     doc.SketchManager.InsertSketch True
9039     Set feature = NewestFeature()
9040     Remember "0", feature
9041     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9044     doc.ClearSelection2 True
9045     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9047     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9049     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9050     Remember "1", feature
9051     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
9052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9054     doc.ClearSelection2 True
9055     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9057     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9059     doc.GraphicsRedraw2
9060     Set feature = lastFeature
9061     Remember "2", feature
9062     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
9063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9065     doc.ClearSelection2 True
9066     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9068     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9070     doc.GraphicsRedraw2
9071     Set feature = lastFeature
9072     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9079     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9082     doc.ClearSelection2 True
9083     StartSketch "XY", Nothing, 0.0#
9084     p = LocalPoint(0.0#, 0.0#, 0.0#)
9085     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
9086     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9088     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
9089     EndEntity
9090     Require segment, "Sketch entity creation failed"
9091     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9093     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9095     doc.SketchManager.InsertSketch True
9096     Set feature = NewestFeature()
9097     Remember "0", feature
9098     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9101     doc.ClearSelection2 True
9102     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9104     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9106     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9107     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9115     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9118     doc.ClearSelection2 True
9119     StartSketch "XY", Nothing, 0.0#
9120     p = LocalPoint(0.0#, 0.0#, 0.0#)
9121     q = LocalPoint(0.1#, 0.06#, 0.0#)
9122     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9123     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9125     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9126     EndEntity
9127     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9128     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9129     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9131     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9133     doc.SketchManager.InsertSketch True
9134     Set feature = NewestFeature()
9135     Remember "0", feature
9136     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9139     doc.ClearSelection2 True
9140     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9141     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9149     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9152     doc.ClearSelection2 True
9153     StartSketch "XY", Nothing, 0.0#
9154     p = LocalPoint(0.0#, 0.0#, 0.0#)
9155     q = LocalPoint(0.1#, 0.06#, 0.0#)
9156     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9157     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9159     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9160     EndEntity
9161     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9162     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9163     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9167     doc.SketchManager.InsertSketch True
9168     Set feature = NewestFeature()
9169     Remember "0", feature
9170     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9173     doc.ClearSelection2 True
9174     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
9175     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9187     doc.ClearSelection2 True
9188     StartSketch "XY", Nothing, 0.0#
9189     p = LocalPoint(0.0#, 0.0#, 0.0#)
9190     q = LocalPoint(0.1#, 0.06#, 0.0#)
9191     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9195     EndEntity
9196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9202     doc.SketchManager.InsertSketch True
9203     Set feature = NewestFeature()
9204     Remember "0", feature
9205     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9208     doc.ClearSelection2 True
9209     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9210     Remember "1", feature
9211     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9214     doc.ClearSelection2 True
9215     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9216     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9217     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9226     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9229     doc.ClearSelection2 True
9230     StartSketch "XY", Nothing, 0.0#
9231     p = LocalPoint(0.0#, 0.0#, 0.0#)
9232     q = LocalPoint(0.1#, 0.06#, 0.0#)
9233     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9234     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9236     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9237     EndEntity
9238     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9239     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9240     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9242     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9244     doc.SketchManager.InsertSketch True
9245     Set feature = NewestFeature()
9246     Remember "0", feature
9247     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9250     doc.ClearSelection2 True
9251     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9252     Remember "1", feature
9253     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9256     doc.ClearSelection2 True
9257     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9258     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9259     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9268     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9271     doc.ClearSelection2 True
9272     StartSketch "XY", Nothing, 0.0#
9273     p = LocalPoint(0.0#, 0.0#, 0.0#)
9274     q = LocalPoint(0.1#, 0.06#, 0.0#)
9275     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9276     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9278     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9279     EndEntity
9280     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9281     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9282     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9284     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9286     doc.SketchManager.InsertSketch True
9287     Set feature = NewestFeature()
9288     Remember "0", feature
9289     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9292     doc.ClearSelection2 True
9293     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9294     Remember "1", feature
9295     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9298     doc.ClearSelection2 True
9299     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9300     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9301     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9310     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9313     doc.ClearSelection2 True
9314     StartSketch "XY", Nothing, 0.0#
9315     p = LocalPoint(0.0#, 0.0#, 0.0#)
9316     q = LocalPoint(0.1#, 0.06#, 0.0#)
9317     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9318     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9320     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9321     EndEntity
9322     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9323     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9324     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9326     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9328     doc.SketchManager.InsertSketch True
9329     Set feature = NewestFeature()
9330     Remember "0", feature
9331     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9334     doc.ClearSelection2 True
9335     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9336     Remember "1", feature
9337     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9340     doc.ClearSelection2 True
9341     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9342     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9343     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9352     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9355     doc.ClearSelection2 True
9356     StartSketch "XY", Nothing, 0.0#
9357     p = LocalPoint(0.0#, 0.0#, 0.0#)
9358     q = LocalPoint(0.1#, 0.06#, 0.0#)
9359     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9360     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9362     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9363     EndEntity
9364     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9365     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9366     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9368     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9370     doc.SketchManager.InsertSketch True
9371     Set feature = NewestFeature()
9372     Remember "0", feature
9373     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9376     doc.ClearSelection2 True
9377     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9378     Remember "1", feature
9379     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9382     doc.ClearSelection2 True
9383     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9384     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9385     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
9395     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9398     doc.ClearSelection2 True
9399     StartSketch "XY", Nothing, 0.0#
9400     p = LocalPoint(0.0#, 0.0#, 0.0#)
9401     q = LocalPoint(0.1#, 0.06#, 0.0#)
9402     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9403     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9405     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9406     EndEntity
9407     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9408     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9409     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9411     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9413     doc.SketchManager.InsertSketch True
9414     Set feature = NewestFeature()
9415     Remember "0", feature
9416     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9419     doc.ClearSelection2 True
9420     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9421     Remember "1", feature
9422     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9425     doc.ClearSelection2 True
9426     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9427     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
9428     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9429     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
9439     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9442     doc.ClearSelection2 True
9443     StartSketch "XY", Nothing, 0.0#
9444     p = LocalPoint(0.0#, 0.0#, 0.0#)
9445     q = LocalPoint(0.1#, 0.06#, 0.0#)
9446     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9447     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9449     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9450     EndEntity
9451     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9452     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9453     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9455     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9457     doc.SketchManager.InsertSketch True
9458     Set feature = NewestFeature()
9459     Remember "0", feature
9460     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9463     doc.ClearSelection2 True
9464     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9465     Remember "1", feature
9466     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9469     doc.ClearSelection2 True
9470     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9471     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
9472     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9473     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9482     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9485     doc.ClearSelection2 True
9486     StartSketch "XY", Nothing, 0.0#
9487     p = LocalPoint(0.0#, 0.0#, 0.0#)
9488     q = LocalPoint(0.1#, 0.06#, 0.0#)
9489     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9490     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9492     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9493     EndEntity
9494     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9495     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9496     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9498     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9500     doc.SketchManager.InsertSketch True
9501     Set feature = NewestFeature()
9502     Remember "0", feature
9503     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9506     doc.ClearSelection2 True
9507     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9508     Remember "1", feature
9509     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9512     doc.ClearSelection2 True
9513     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9514     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#, 0)
9515     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9528     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9531     doc.ClearSelection2 True
9532     StartSketch "XY", Nothing, 0.0#
9533     p = LocalPoint(0.0#, 0.0#, 0.0#)
9534     q = LocalPoint(0.1#, 0.06#, 0.0#)
9535     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9536     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9538     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9539     EndEntity
9540     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9541     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9542     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9544     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9546     doc.SketchManager.InsertSketch True
9547     Set feature = NewestFeature()
9548     Remember "0", feature
9549     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9552     doc.ClearSelection2 True
9553     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9554     Remember "1", feature
9555     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 2, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""k_factor"": 0.3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9558     doc.ClearSelection2 True
9559     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9560     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)
9561     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9570     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9573     doc.ClearSelection2 True
9574     StartSketch "XY", Nothing, 0.0#
9575     p = LocalPoint(0.0#, 0.0#, 0.0#)
9576     q = LocalPoint(0.1#, 0.06#, 0.0#)
9577     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9578     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9580     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9581     EndEntity
9582     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9583     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9584     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9586     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9588     doc.SketchManager.InsertSketch True
9589     Set feature = NewestFeature()
9590     Remember "0", feature
9591     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9594     doc.ClearSelection2 True
9595     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9596     Remember "1", feature
9597     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9600     doc.ClearSelection2 True
9601     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9602     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9603     Set flangeEdges(0) = segment
9604     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9605     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9606     Set flangeEdges(1) = segment
9607     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9608     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9609     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9610     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9619     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9622     doc.ClearSelection2 True
9623     StartSketch "XY", Nothing, 0.0#
9624     p = LocalPoint(0.0#, 0.0#, 0.0#)
9625     q = LocalPoint(0.1#, 0.06#, 0.0#)
9626     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9627     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9629     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9630     EndEntity
9631     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9632     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9633     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9635     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9637     doc.SketchManager.InsertSketch True
9638     Set feature = NewestFeature()
9639     Remember "0", feature
9640     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9641     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9643     doc.ClearSelection2 True
9644     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9645     Remember "1", feature
9646     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9649     doc.ClearSelection2 True
9650     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9651     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9652     Set flangeEdges(0) = segment
9653     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9654     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9655     Set flangeEdges(1) = segment
9656     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9657     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9658     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
9659     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9668     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9671     doc.ClearSelection2 True
9672     StartSketch "XY", Nothing, 0.0#
9673     p = LocalPoint(0.0#, 0.0#, 0.0#)
9674     q = LocalPoint(0.1#, 0.06#, 0.0#)
9675     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9676     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9678     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9679     EndEntity
9680     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9681     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9682     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9684     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9686     doc.SketchManager.InsertSketch True
9687     Set feature = NewestFeature()
9688     Remember "0", feature
9689     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9692     doc.ClearSelection2 True
9693     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9694     Remember "1", feature
9695     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9698     doc.ClearSelection2 True
9699     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9700     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9701     Set flangeEdges(0) = segment
9702     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9703     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9704     Set flangeEdges(1) = segment
9705     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9706     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9707     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
9708     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9717     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9720     doc.ClearSelection2 True
9721     StartSketch "XY", Nothing, 0.0#
9722     p = LocalPoint(0.0#, 0.0#, 0.0#)
9723     q = LocalPoint(0.1#, 0.06#, 0.0#)
9724     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9725     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9727     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9728     EndEntity
9729     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9730     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9731     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9733     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9735     doc.SketchManager.InsertSketch True
9736     Set feature = NewestFeature()
9737     Remember "0", feature
9738     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9741     doc.ClearSelection2 True
9742     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9743     Remember "1", feature
9744     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9747     doc.ClearSelection2 True
9748     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9749     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9750     Set flangeEdges(0) = segment
9751     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9752     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9753     Set flangeEdges(1) = segment
9754     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9755     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9756     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
9757     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9766     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9769     doc.ClearSelection2 True
9770     StartSketch "XY", Nothing, 0.0#
9771     p = LocalPoint(0.0#, 0.0#, 0.0#)
9772     q = LocalPoint(0.1#, 0.06#, 0.0#)
9773     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9774     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9776     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9777     EndEntity
9778     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9779     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9780     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9782     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9784     doc.SketchManager.InsertSketch True
9785     Set feature = NewestFeature()
9786     Remember "0", feature
9787     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9790     doc.ClearSelection2 True
9791     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9792     Remember "1", feature
9793     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9796     doc.ClearSelection2 True
9797     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9798     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9799     Set flangeEdges(0) = segment
9800     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9801     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9802     Set flangeEdges(1) = segment
9803     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9804     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#, 0)
9805     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
9806     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9815     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9818     doc.ClearSelection2 True
9819     StartSketch "XY", Nothing, 0.0#
9820     p = LocalPoint(0.0#, 0.0#, 0.0#)
9821     q = LocalPoint(0.1#, 0.06#, 0.0#)
9822     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9823     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9825     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9826     EndEntity
9827     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9828     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9829     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9833     doc.SketchManager.InsertSketch True
9834     Set feature = NewestFeature()
9835     Remember "0", feature
9836     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9839     doc.ClearSelection2 True
9840     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9841     Remember "1", feature
9842     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9845     doc.ClearSelection2 True
9846     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9847     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9848     Set flangeEdges(0) = segment
9849     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9850     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9851     Set flangeEdges(1) = segment
9852     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9853     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#, 0)
9854     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9855     Remember "2", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9864     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9867     doc.ClearSelection2 True
9868     StartSketch "XY", Nothing, 0.0#
9869     p = LocalPoint(0.0#, 0.0#, 0.0#)
9870     q = LocalPoint(0.1#, 0.06#, 0.0#)
9871     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9872     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9874     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9875     EndEntity
9876     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9877     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9878     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9880     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9882     doc.SketchManager.InsertSketch True
9883     Set feature = NewestFeature()
9884     Remember "0", feature
9885     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9888     doc.ClearSelection2 True
9889     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9890     Remember "1", feature
9891     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9894     doc.ClearSelection2 True
9895     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9896     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9897     Remember "2", feature
9898     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9901     doc.ClearSelection2 True
9902     p = Array(0.05#, 0.06#, 0.022#)
9903     p(2) = FlangeTop(p(2), 2, 1)
9904     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9905     Remember "3", feature
End Sub

Private Sub Build57()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9914     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9917     doc.ClearSelection2 True
9918     StartSketch "XY", Nothing, 0.0#
9919     p = LocalPoint(0.0#, 0.0#, 0.0#)
9920     q = LocalPoint(0.1#, 0.06#, 0.0#)
9921     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9922     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9924     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9925     EndEntity
9926     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9927     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9928     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9930     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9932     doc.SketchManager.InsertSketch True
9933     Set feature = NewestFeature()
9934     Remember "0", feature
9935     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9938     doc.ClearSelection2 True
9939     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9940     Remember "1", feature
9941     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9944     doc.ClearSelection2 True
9945     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9946     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9947     Remember "2", feature
9948     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9951     doc.ClearSelection2 True
9952     p = Array(0.05#, 0.06#, 0.022#)
9953     p(2) = FlangeTop(p(2), 2, 1)
9954     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9955     Remember "3", feature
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
9976     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9979     doc.ClearSelection2 True
9980     StartSketch "XY", Nothing, 0.0#
9981     p = LocalPoint(0.0#, 0.0#, 0.0#)
9982     q = LocalPoint(0.1#, 0.06#, 0.0#)
9983     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9984     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9986     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9987     EndEntity
9988     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9989     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9990     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9994     doc.SketchManager.InsertSketch True
9995     Set feature = NewestFeature()
9996     Remember "0", feature
9997     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10000     doc.ClearSelection2 True
10001     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10002     Remember "1", feature
10003     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10006     doc.ClearSelection2 True
10007     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10008     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10009     Remember "2", feature
10010     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10013     doc.ClearSelection2 True
10014     p = Array(0.05#, 0.06#, 0.022#)
10015     p(2) = FlangeTop(p(2), 2, 1)
10016     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
10017     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10026     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10029     doc.ClearSelection2 True
10030     StartSketch "XY", Nothing, 0.0#
10031     p = LocalPoint(0.0#, 0.0#, 0.0#)
10032     q = LocalPoint(0.1#, 0.06#, 0.0#)
10033     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10034     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10036     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10037     EndEntity
10038     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10039     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10040     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10042     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10044     doc.SketchManager.InsertSketch True
10045     Set feature = NewestFeature()
10046     Remember "0", feature
10047     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10050     doc.ClearSelection2 True
10051     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10052     Remember "1", feature
10053     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10056     doc.ClearSelection2 True
10057     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10058     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10059     Remember "2", feature
10060     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10063     doc.ClearSelection2 True
10064     p = Array(0.05#, 0.06#, 0.022#)
10065     p(2) = FlangeTop(p(2), 2, 1)
10066     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
10067     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10076     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10079     doc.ClearSelection2 True
10080     StartSketch "XY", Nothing, 0.0#
10081     p = LocalPoint(0.0#, 0.0#, 0.0#)
10082     q = LocalPoint(0.1#, 0.06#, 0.0#)
10083     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10084     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10086     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10087     EndEntity
10088     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10089     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10090     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10092     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10094     doc.SketchManager.InsertSketch True
10095     Set feature = NewestFeature()
10096     Remember "0", feature
10097     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10100     doc.ClearSelection2 True
10101     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10102     Remember "1", feature
10103     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10106     doc.ClearSelection2 True
10107     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10108     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10109     Set flangeEdges(0) = segment
10110     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10111     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10112     Set flangeEdges(1) = segment
10113     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10114     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10115     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
10116     Remember "2", feature
10117     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10120     doc.ClearSelection2 True
10121     Set feature = FoldedFlatPattern()
10122     Remember "3", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10131     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10134     doc.ClearSelection2 True
10135     StartSketch "XY", Nothing, 0.0#
10136     p = LocalPoint(0.0#, 0.0#, 0.0#)
10137     q = LocalPoint(0.1#, 0.06#, 0.0#)
10138     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10139     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10141     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10142     EndEntity
10143     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10144     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10145     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10149     doc.SketchManager.InsertSketch True
10150     Set feature = NewestFeature()
10151     Remember "0", feature
10152     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10155     doc.ClearSelection2 True
10156     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10157     Remember "1", feature
10158     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10161     doc.ClearSelection2 True
10162     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10163     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#, 0)
10164     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10173     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10176     doc.ClearSelection2 True
10177     StartSketch "XY", Nothing, 0.0#
10178     p = LocalPoint(0.0#, 0.0#, 0.0#)
10179     q = LocalPoint(0.1#, 0.06#, 0.0#)
10180     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10181     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10183     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10184     EndEntity
10185     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10186     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10187     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10189     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10191     doc.SketchManager.InsertSketch True
10192     Set feature = NewestFeature()
10193     Remember "0", feature
10194     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10197     doc.ClearSelection2 True
10198     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10199     Remember "1", feature
10200     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10203     doc.ClearSelection2 True
10204     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10205     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
10206     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10215     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10218     doc.ClearSelection2 True
10219     StartSketch "XY", Nothing, 0.0#
10220     p = LocalPoint(0.0#, 0.0#, 0.0#)
10221     q = LocalPoint(0.1#, 0.06#, 0.0#)
10222     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10223     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10225     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10226     EndEntity
10227     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10228     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10229     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10233     doc.SketchManager.InsertSketch True
10234     Set feature = NewestFeature()
10235     Remember "0", feature
10236     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10239     doc.ClearSelection2 True
10240     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10241     Remember "1", feature
10242     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10245     doc.ClearSelection2 True
10246     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10247     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
10248     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segment As Object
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
10284     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10287     doc.ClearSelection2 True
10288     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10289     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0)
10290     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10298     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10301     doc.ClearSelection2 True
10302     StartSketch "XY", Nothing, 0.0#
10303     p = LocalPoint(0.0#, 0.0#, 0.0#)
10304     q = LocalPoint(0.1#, 0.06#, 0.0#)
10305     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10306     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10308     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10309     EndEntity
10310     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10311     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10312     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10316     doc.SketchManager.InsertSketch True
10317     Set feature = NewestFeature()
10318     Remember "0", feature
10319     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10322     doc.ClearSelection2 True
10323     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10324     Remember "1", feature
10325     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10328     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10330     doc.ClearSelection2 True
10331     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
10332     Set feature = BreakCornerFeature(0.003#)
10333     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10341     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10344     doc.ClearSelection2 True
10345     StartSketch "XY", Nothing, 0.0#
10346     p = LocalPoint(0.0#, 0.0#, 0.0#)
10347     q = LocalPoint(0.1#, 0.06#, 0.0#)
10348     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10349     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10351     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10352     EndEntity
10353     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10354     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10355     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10359     doc.SketchManager.InsertSketch True
10360     Set feature = NewestFeature()
10361     Remember "0", feature
10362     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10365     doc.ClearSelection2 True
10366     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10367     Remember "1", feature
10368     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10373     doc.ClearSelection2 True
10374     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
10375     Set feature = BreakCornerFeature(0.005#)
10376     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10384     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10387     doc.ClearSelection2 True
10388     StartSketch "XY", Nothing, 0.0#
10389     p = LocalPoint(0.0#, 0.0#, 0.0#)
10390     q = LocalPoint(0.1#, 0.06#, 0.0#)
10391     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10392     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10394     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10395     EndEntity
10396     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10397     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10398     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10400     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10402     doc.SketchManager.InsertSketch True
10403     Set feature = NewestFeature()
10404     Remember "0", feature
10405     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10408     doc.ClearSelection2 True
10409     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10410     Remember "1", feature
10411     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10414     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10416     doc.ClearSelection2 True
10417     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
10418     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
10419     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
10420     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
10421     Set feature = BreakCornerFeature(0.003#)
10422     Remember "2", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10431     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10434     doc.ClearSelection2 True
10435     StartSketch "XY", Nothing, 0.0#
10436     p = LocalPoint(0.0#, 0.0#, 0.0#)
10437     q = LocalPoint(0.1#, 0.06#, 0.0#)
10438     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10439     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10441     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10442     EndEntity
10443     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10444     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10445     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10447     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10449     doc.SketchManager.InsertSketch True
10450     Set feature = NewestFeature()
10451     Remember "0", feature
10452     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10455     doc.ClearSelection2 True
10456     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10457     Remember "1", feature
10458     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10461     doc.ClearSelection2 True
10462     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10463     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10465     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10466     Remember "hole", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10477     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10480     doc.ClearSelection2 True
10481     StartSketch "XY", Nothing, 0.0#
10482     p = LocalPoint(0.0#, 0.0#, 0.0#)
10483     q = LocalPoint(0.1#, 0.06#, 0.0#)
10484     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10485     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10487     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10488     EndEntity
10489     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10490     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10491     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10493     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10495     doc.SketchManager.InsertSketch True
10496     Set feature = NewestFeature()
10497     Remember "0", feature
10498     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10501     doc.ClearSelection2 True
10502     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10503     Remember "1", feature
10504     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10507     doc.ClearSelection2 True
10508     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10509     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10511     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10512     Remember "hole", feature
10513     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10516     doc.ClearSelection2 True
10517     Set axis1 = WorldAxis(1, 0, 0)
10518     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10522     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10524     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10525     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10527     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10529     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10530     Remember "pattern", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10541     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10544     doc.ClearSelection2 True
10545     StartSketch "XY", Nothing, 0.0#
10546     p = LocalPoint(0.0#, 0.0#, 0.0#)
10547     q = LocalPoint(0.1#, 0.06#, 0.0#)
10548     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10549     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10551     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10552     EndEntity
10553     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10554     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10555     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10557     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10559     doc.SketchManager.InsertSketch True
10560     Set feature = NewestFeature()
10561     Remember "0", feature
10562     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10565     doc.ClearSelection2 True
10566     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10567     Remember "1", feature
10568     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10571     doc.ClearSelection2 True
10572     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10573     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10575     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10576     Remember "hole", feature
10577     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10580     doc.ClearSelection2 True
10581     Set axis1 = WorldAxis(1, 0, 0)
10582     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10584     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10586     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10588     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10589     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10591     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10593     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10594     Remember "pattern", feature
10595     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
10596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10598     doc.ClearSelection2 True
10599     Set feature = ReferencePlane("YZ", 0.05#)
10600     Remember "4", feature
10601     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
10602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10604     doc.ClearSelection2 True
10605     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
10607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10609     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
10610     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10612     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
10613     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10615     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
10617     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
10618     Remember "5", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10629     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10632     doc.ClearSelection2 True
10633     StartSketch "XY", Nothing, 0.0#
10634     p = LocalPoint(0.0#, 0.0#, 0.0#)
10635     q = LocalPoint(0.1#, 0.06#, 0.0#)
10636     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10637     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10639     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10640     EndEntity
10641     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10642     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10643     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10645     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10647     doc.SketchManager.InsertSketch True
10648     Set feature = NewestFeature()
10649     Remember "0", feature
10650     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10653     doc.ClearSelection2 True
10654     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10655     Remember "1", feature
10656     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10659     doc.ClearSelection2 True
10660     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10661     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10663     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10664     Remember "hole", feature
10665     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10668     doc.ClearSelection2 True
10669     Set axis1 = WorldAxis(1, 0, 0)
10670     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10672     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10674     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10676     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10677     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10679     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10681     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10682     Remember "pattern", feature
10683     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
10684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10686     doc.ClearSelection2 True
10687     Set feature = ReferencePlane("YZ", 0.05#)
10688     Remember "4", feature
10689     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
10690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10692     doc.ClearSelection2 True
10693     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
10695     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10697     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
10698     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10700     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
10701     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10703     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
10705     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
10706     Remember "5", feature
10707     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10710     doc.ClearSelection2 True
10711     Set feature = FoldedFlatPattern()
10712     Remember "6", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
10718     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10721     doc.ClearSelection2 True
10722     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10723     Set feature = InsertComponent("P01a", "block", transform, True)
10724     Remember "0", feature
10725     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10728     doc.ClearSelection2 True
10729     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10730     Set feature = InsertComponent("P02a", "ring", transform, False)
10731     Remember "1", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
10737     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10740     doc.ClearSelection2 True
10741     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10742     Set feature = InsertComponent("P01a", "block", transform, True)
10743     Remember "0", feature
10744     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10747     doc.ClearSelection2 True
10748     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10749     Set feature = InsertComponent("P02a", "ring", transform, False)
10750     Remember "1", feature
10751     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
10752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10754     doc.ClearSelection2 True
10755     Set feature = components("block")
10756     Ground feature, False
10757     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
10763     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10766     doc.ClearSelection2 True
10767     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10768     Set feature = InsertComponent("P01a", "block", transform, True)
10769     Remember "0", feature
10770     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10773     doc.ClearSelection2 True
10774     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10775     Set feature = InsertComponent("P02a", "ring", transform, False)
10776     Remember "1", feature
10777     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
10778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10780     doc.ClearSelection2 True
10781     Set feature = components("ring")
10782     Ground feature, True
10783     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
10789     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10792     doc.ClearSelection2 True
10793     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10794     Set feature = InsertComponent("P01a", "block", transform, True)
10795     Remember "0", feature
10796     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10799     doc.ClearSelection2 True
10800     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10801     Set feature = InsertComponent("P02a", "ring", transform, False)
10802     Remember "1", feature
10803     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
10804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10806     doc.ClearSelection2 True
10807     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
10809     feature.Visible = 0
10810     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
10816     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10819     doc.ClearSelection2 True
10820     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10821     Set feature = InsertComponent("P01a", "block", transform, True)
10822     Remember "0", feature
10823     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10826     doc.ClearSelection2 True
10827     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10828     Set feature = InsertComponent("P02a", "ring", transform, False)
10829     Remember "1", feature
10830     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
10831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10833     doc.ClearSelection2 True
10834     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
10836     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
10837     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10843     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10846     doc.ClearSelection2 True
10847     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10848     Set feature = InsertComponent("P01a", "block", transform, True)
10849     Remember "0", feature
10850     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10853     doc.ClearSelection2 True
10854     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10855     Set feature = InsertComponent("P02a", "ring", transform, False)
10856     Remember "1", feature
10857     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10860     doc.ClearSelection2 True
10861     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10863     doc.ClearSelection2 True
10864     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10865     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10866     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10867     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10873     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10876     doc.ClearSelection2 True
10877     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10878     Set feature = InsertComponent("P01a", "block", transform, True)
10879     Remember "0", feature
10880     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10883     doc.ClearSelection2 True
10884     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10885     Set feature = InsertComponent("P02a", "ring", transform, False)
10886     Remember "1", feature
10887     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10890     doc.ClearSelection2 True
10891     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10893     doc.ClearSelection2 True
10894     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10895     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10896     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10897     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10903     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10906     doc.ClearSelection2 True
10907     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10908     Set feature = InsertComponent("P01a", "block", transform, True)
10909     Remember "0", feature
10910     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10913     doc.ClearSelection2 True
10914     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10915     Set feature = InsertComponent("P02a", "ring", transform, False)
10916     Remember "1", feature
10917     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10920     doc.ClearSelection2 True
10921     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10923     doc.ClearSelection2 True
10924     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10925     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10926     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10927     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10933     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10936     doc.ClearSelection2 True
10937     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10938     Set feature = InsertComponent("P01a", "block", transform, True)
10939     Remember "0", feature
10940     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10943     doc.ClearSelection2 True
10944     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10945     Set feature = InsertComponent("P02a", "ring", transform, False)
10946     Remember "1", feature
10947     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10950     doc.ClearSelection2 True
10951     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10953     doc.ClearSelection2 True
10954     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10955     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10956     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10957     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10963     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10966     doc.ClearSelection2 True
10967     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10968     Set feature = InsertComponent("P01a", "block", transform, True)
10969     Remember "0", feature
10970     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10973     doc.ClearSelection2 True
10974     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10975     Set feature = InsertComponent("P02a", "ring", transform, False)
10976     Remember "1", feature
10977     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10980     doc.ClearSelection2 True
10981     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10983     doc.ClearSelection2 True
10984     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10985     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10986     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10987     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10993     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10996     doc.ClearSelection2 True
10997     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10998     Set feature = InsertComponent("P01a", "block", transform, True)
10999     Remember "0", feature
11000     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11003     doc.ClearSelection2 True
11004     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11005     Set feature = InsertComponent("P02a", "ring", transform, False)
11006     Remember "1", feature
11007     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11010     doc.ClearSelection2 True
11011     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11013     doc.ClearSelection2 True
11014     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
11015     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
11016     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
11017     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
11023     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11026     doc.ClearSelection2 True
11027     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11028     Set feature = InsertComponent("P03a", "P03a", transform, True)
11029     Remember "0", feature
11030     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11033     doc.ClearSelection2 True
11034     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11035     Set feature = InsertComponent("P16a", "P16a", transform, False)
11036     Remember "1", feature
11037     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11040     doc.ClearSelection2 True
11041     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11043     doc.ClearSelection2 True
11044     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11045     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11046     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11047     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11049     doc.ClearSelection2 True
11050     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11051     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11052     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11053     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
11059     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11062     doc.ClearSelection2 True
11063     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11064     Set feature = InsertComponent("P03a", "P03a", transform, True)
11065     Remember "0", feature
11066     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11069     doc.ClearSelection2 True
11070     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11071     Set feature = InsertComponent("P16a", "P16a", transform, False)
11072     Remember "1", feature
11073     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11076     doc.ClearSelection2 True
11077     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11079     doc.ClearSelection2 True
11080     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11081     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11082     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11083     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11085     doc.ClearSelection2 True
11086     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11087     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11088     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11089     Remember "2", feature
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
11101     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11104     doc.ClearSelection2 True
11105     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11106     Set feature = InsertComponent("P01a", "P01a", transform, True)
11107     Remember "0", feature
11108     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11111     doc.ClearSelection2 True
11112     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11113     Set feature = InsertComponent("P16a", "P16a", transform, False)
11114     Remember "1", feature
11115     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11118     doc.ClearSelection2 True
11119     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11120     tangentTry = 0
11121     tangentAlign = 1
11122     tangentLog = ""
11123     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11125         doc.ClearSelection2 True
11126         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11127         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11128         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11129         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
11130         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
11131         If tangentOk Then Exit Do
11132         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
11133         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11135         doc.EditUndo2 1
11136         tangentAlign = 1 - tangentAlign
11137         tangentTry = tangentTry + 1
    Loop
11139     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
11140     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
11141     Remember "2", feature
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
11153     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11156     doc.ClearSelection2 True
11157     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11158     Set feature = InsertComponent("P01a", "P01a", transform, True)
11159     Remember "0", feature
11160     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11163     doc.ClearSelection2 True
11164     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11165     Set feature = InsertComponent("P16a", "P16a", transform, False)
11166     Remember "1", feature
11167     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11170     doc.ClearSelection2 True
11171     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11172     tangentTry = 0
11173     tangentAlign = 0
11174     tangentLog = ""
11175     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11177         doc.ClearSelection2 True
11178         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11179         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11180         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11181         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
11182         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
11183         If tangentOk Then Exit Do
11184         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
11185         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11187         doc.EditUndo2 1
11188         tangentAlign = 1 - tangentAlign
11189         tangentTry = tangentTry + 1
    Loop
11191     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
11192     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
11193     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
11202     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11205     doc.ClearSelection2 True
11206     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11207     Set feature = InsertComponent("P01a", "block", transform, True)
11208     Remember "0", feature
11209     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11212     doc.ClearSelection2 True
11213     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11214     Set feature = InsertComponent("P02a", "ring", transform, False)
11215     Remember "1", feature
11216     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
11217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11219     doc.ClearSelection2 True
11220     Set axis1 = WorldAxis(1, 0, 0)
11221     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11223     doc.ClearSelection2 True
11224     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
11226     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
11228     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
11230     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11232     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11234     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11236     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
11237     Remember "2", feature
End Sub

Private Sub Build91()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
11260     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
11261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11263     doc.ClearSelection2 True
11264     Set axis1 = WorldAxis(1, 0, 0)
11265     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11267     doc.ClearSelection2 True
11268     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
11270     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
11272     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
11274     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11276     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11278     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11280     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
11281     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
11287     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11290     doc.ClearSelection2 True
11291     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11292     Set feature = InsertComponent("P01a", "block", transform, True)
11293     Remember "0", feature
11294     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11297     doc.ClearSelection2 True
11298     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11299     Set feature = InsertComponent("P02a", "ring", transform, False)
11300     Remember "1", feature
11301     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
11302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11304     doc.ClearSelection2 True
11305     AddConfigurationState "second", Array("ring"), "master"
11306     Set feature = lastFeature
11307     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
11313     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11316     doc.ClearSelection2 True
11317     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11318     Set feature = InsertComponent("P01a", "block", transform, True)
11319     Remember "0", feature
11320     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11321     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11323     doc.ClearSelection2 True
11324     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11325     Set feature = InsertComponent("P02a", "ring", transform, False)
11326     Remember "1", feature
11327     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
11328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11330     doc.ClearSelection2 True
11331     AddConfigurationState "second", Array("ring"), "second"
11332     Set feature = lastFeature
11333     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
11339     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11342     doc.ClearSelection2 True
11343     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11344     Set feature = InsertComponent("P01a", "block", transform, True)
11345     Remember "0", feature
11346     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11349     doc.ClearSelection2 True
11350     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11351     Set feature = InsertComponent("P02a", "ring", transform, False)
11352     Remember "1", feature
11353     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
11354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11356     doc.ClearSelection2 True
11357     AddDisplayStateState "View1", Array("ring"), "Default"
11358     Set feature = lastFeature
11359     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim transform As Variant
11365     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11368     doc.ClearSelection2 True
11369     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11370     Set feature = InsertComponent("P01a", "block", transform, True)
11371     Remember "0", feature
11372     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11375     doc.ClearSelection2 True
11376     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11377     Set feature = InsertComponent("P02a", "ring", transform, False)
11378     Remember "1", feature
11379     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
11380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11382     doc.ClearSelection2 True
11383     AddDisplayStateState "View1", Array("ring"), "View1"
11384     Set feature = lastFeature
11385     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
11392     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11395     doc.ClearSelection2 True
11396     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11397     Set feature = InsertComponent("P01a", "block", transform, True)
11398     Remember "0", feature
11399     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11402     doc.ClearSelection2 True
11403     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11404     Set feature = InsertComponent("P02a", "ring", transform, False)
11405     Remember "1", feature
11406     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
11407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11409     doc.ClearSelection2 True
11410     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
11412     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
11414     doc.GraphicsRedraw2
11415     Set feature = lastFeature
11416     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
11423     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11426     doc.ClearSelection2 True
11427     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11428     Set feature = InsertComponent("P01a", "block", transform, True)
11429     Remember "0", feature
11430     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11433     doc.ClearSelection2 True
11434     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11435     Set feature = InsertComponent("P02a", "ring", transform, False)
11436     Remember "1", feature
11437     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
11438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11440     doc.ClearSelection2 True
11441     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
11443     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
11445     doc.GraphicsRedraw2
11446     Set feature = lastFeature
11447     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim transform As Variant
11453     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11456     doc.ClearSelection2 True
11457     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11458     Set feature = InsertComponent("P01a", "block", transform, True)
11459     Remember "0", feature
11460     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11463     doc.ClearSelection2 True
11464     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
11465     Set feature = InsertComponent("P01a", "block2", transform, False)
11466     Remember "1", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim transform As Variant
11472     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11475     doc.ClearSelection2 True
11476     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11477     Set feature = InsertComponent("P01a", "block", transform, True)
11478     Remember "0", feature
11479     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 20], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""X"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11482     doc.ClearSelection2 True
11483     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.04#, 0.0#, 0.02#, 1, 0, 0, 0)
11484     Set feature = InsertComponent("P01a", "block2", transform, False)
11485     Remember "1", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim transform As Variant
11491     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11494     doc.ClearSelection2 True
11495     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11496     Set feature = InsertComponent("P01a", "block", transform, True)
11497     Remember "0", feature
11498     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Y"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11501     doc.ClearSelection2 True
11502     transform = Array(0.0#, 0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
11503     Set feature = InsertComponent("P01a", "block2", transform, False)
11504     Remember "1", feature
End Sub

Private Sub Build101()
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
11539     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11542     doc.ClearSelection2 True
11543     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11544     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
11545     Remember "2", feature
End Sub

Private Sub Build102()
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
11580     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": true, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11583     doc.ClearSelection2 True
11584     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11585     Set feature = InsertSubassembly("A12-sub", "sub", transform, True)
11586     Remember "2", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim transform As Variant
11592     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11595     doc.ClearSelection2 True
11596     BeginSubassembly "A12-sub"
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
11611     EndSubassembly "A12-sub"
11612     Set feature = doc
11613     Remember "0", feature
11614     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11617     doc.ClearSelection2 True
11618     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11619     Set feature = InsertComponent("P02a", "ring", transform, True)
11620     Remember "1", feature
11621     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11624     doc.ClearSelection2 True
11625     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11626     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
11627     Remember "2", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim transform As Variant
11633     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11636     doc.ClearSelection2 True
11637     BeginSubassembly "A13-pair"
11638     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11641     doc.ClearSelection2 True
11642     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11643     Set feature = InsertComponent("P01a", "block", transform, True)
11644     Remember "0", feature
11645     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11648     doc.ClearSelection2 True
11649     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11650     Set feature = InsertComponent("P16a", "pin", transform, True)
11651     Remember "1", feature
11652     EndSubassembly "A13-pair"
11653     Set feature = doc
11654     Remember "0", feature
11655     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11658     doc.ClearSelection2 True
11659     BeginSubassembly "A13-mid"
11660     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11663     doc.ClearSelection2 True
11664     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11665     Set feature = InsertComponent("P02a", "ring", transform, True)
11666     Remember "0", feature
11667     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11670     doc.ClearSelection2 True
11671     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11672     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
11673     Remember "1", feature
11674     EndSubassembly "A13-mid"
11675     Set feature = doc
11676     Remember "1", feature
11677     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11680     doc.ClearSelection2 True
11681     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11682     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
11683     Remember "2", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim transform As Variant
11689     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11692     doc.ClearSelection2 True
11693     BeginSubassembly "A13-pair"
11694     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11697     doc.ClearSelection2 True
11698     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11699     Set feature = InsertComponent("P01a", "block", transform, True)
11700     Remember "0", feature
11701     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11704     doc.ClearSelection2 True
11705     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11706     Set feature = InsertComponent("P16a", "pin", transform, True)
11707     Remember "1", feature
11708     EndSubassembly "A13-pair"
11709     Set feature = doc
11710     Remember "0", feature
11711     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11714     doc.ClearSelection2 True
11715     BeginSubassembly "A13-mid"
11716     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11719     doc.ClearSelection2 True
11720     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11721     Set feature = InsertComponent("P02a", "ring", transform, True)
11722     Remember "0", feature
11723     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11726     doc.ClearSelection2 True
11727     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11728     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
11729     Remember "1", feature
11730     EndSubassembly "A13-mid"
11731     Set feature = doc
11732     Remember "1", feature
11733     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11736     doc.ClearSelection2 True
11737     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11738     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
11739     Remember "2", feature
11740     apiInputs = "op=3 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [80, 0, 0], ""grounded"": false, ""name"": ""mid2"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11743     doc.ClearSelection2 True
11744     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.08#, 0.0#, 0.0#, 1, 0, 0, 0)
11745     Set feature = InsertSubassembly("A13-mid", "mid2", transform, False)
11746     Remember "3", feature
End Sub

Private Sub Build106()
    Dim feature As Object
    Dim transform As Variant
11752     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11755     doc.ClearSelection2 True
11756     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11757     Set feature = InsertComponent("P01a", "block", transform, True)
11758     Remember "0", feature
11759     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11762     doc.ClearSelection2 True
11763     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11764     Set feature = InsertComponent("P01a", "block2", transform, False)
11765     Remember "1", feature
11766     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11769     doc.ClearSelection2 True
11770     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11772     doc.ClearSelection2 True
11773     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11774     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11775     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11776     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11777     Remember "2", feature
11778     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11781     doc.ClearSelection2 True
11782     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11784     doc.ClearSelection2 True
11785     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11786     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11787     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11788     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11789     Remember "3", feature
11790     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11793     doc.ClearSelection2 True
11794     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11796     doc.ClearSelection2 True
11797     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11798     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
11799     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11800     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11801     Remember "4", feature
End Sub

Private Sub Build107()
    Dim feature As Object
    Dim transform As Variant
11807     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11810     doc.ClearSelection2 True
11811     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11812     Set feature = InsertComponent("P01a", "block", transform, True)
11813     Remember "0", feature
11814     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [5, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11817     doc.ClearSelection2 True
11818     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.005#, 0.0#, 0.01#, 1, 0, 0, 0)
11819     Set feature = InsertComponent("P01a", "block2", transform, False)
11820     Remember "1", feature
11821     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11824     doc.ClearSelection2 True
11825     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11827     doc.ClearSelection2 True
11828     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11829     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11830     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11831     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11832     Remember "2", feature
11833     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
11834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11836     doc.ClearSelection2 True
11837     callInputs = "mate block2-rigid-2 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11839     doc.ClearSelection2 True
11840     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11841     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11842     Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower", 5, 0, False, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11843     If feature Is Nothing Then
11844         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
11846         doc.ClearSelection2 True
11847         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11848         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11849         Set feature = TryMate("block2-rigid-2", 1, "limits 0", 5, 0, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11850         If Not feature Is Nothing Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
11852     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11853     If PoseError("block2") > 0.00001 Then
11854         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11856         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
11858         doc.ClearSelection2 True
11859         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11860         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11861         Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower, flip", 5, 0, True, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11862         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
11864             doc.ClearSelection2 True
11865             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11866             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11867             Set feature = TryMate("block2-rigid-2", 1, "limits 0, flip", 5, 0, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
11869         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-rigid-2"
11870         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
11872     Remember "3", feature
11873     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11876     doc.ClearSelection2 True
11877     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11879     doc.ClearSelection2 True
11880     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11881     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
11882     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11883     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11884     Remember "4", feature
End Sub

Private Sub Build108()
    Dim feature As Object
    Dim transform As Variant
11890     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11893     doc.ClearSelection2 True
11894     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11895     Set feature = InsertComponent("P01a", "block", transform, True)
11896     Remember "0", feature
11897     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11900     doc.ClearSelection2 True
11901     transform = Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11902     Set feature = InsertComponent("P01a", "block2", transform, False)
11903     Remember "1", feature
11904     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11907     doc.ClearSelection2 True
11908     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11910     doc.ClearSelection2 True
11911     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11912     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11913     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11914     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11915     Remember "2", feature
11916     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11919     doc.ClearSelection2 True
11920     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11922     doc.ClearSelection2 True
11923     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11924     Pick ComponentGeom("block2", "face", -0.01#, 0.0#, 0.005#, -1, 0, 0), True, 1
11925     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11926     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11927     Remember "3", feature
11928     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11931     doc.ClearSelection2 True
11932     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11934     doc.ClearSelection2 True
11935     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11936     Pick ComponentGeom("block2", "face", 0.0#, -0.015#, 0.005#, 0, -1, 0), True, 1
11937     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11938     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11939     Remember "4", feature
End Sub

Private Sub Build109()
    Dim feature As Object
    Dim transform As Variant
11945     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11948     doc.ClearSelection2 True
11949     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11950     Set feature = InsertComponent("P02a", "ring", transform, True)
11951     Remember "0", feature
11952     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11955     doc.ClearSelection2 True
11956     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11957     Set feature = InsertComponent("P01a", "block", transform, False)
11958     Remember "1", feature
11959     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11962     doc.ClearSelection2 True
11963     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
11965     doc.ClearSelection2 True
11966     PickReference "block", "Origin", False
11967     PickReference "ring", "Origin", True
11968     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11969     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
11970     Remember "2", feature
11971     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11974     doc.ClearSelection2 True
11975     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11977     doc.ClearSelection2 True
11978     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11979     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
11980     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11981     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
11982     Remember "3", feature
11983     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
11984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11986     doc.ClearSelection2 True
11987     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
11989     doc.ClearSelection2 True
11990     PickReference "block", "Right", False
11991     PickReference "ring", "Right", True
11992     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
11993     If feature Is Nothing Then
11994         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
11996         doc.ClearSelection2 True
11997         PickReference "block", "Right", False
11998         PickReference "ring", "Right", True
11999         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12000         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12002     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12003     Remember "4", feature
End Sub

Private Sub Build110()
    Dim feature As Object
    Dim transform As Variant
12009     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12012     doc.ClearSelection2 True
12013     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12014     Set feature = InsertComponent("P02a", "ring", transform, True)
12015     Remember "0", feature
12016     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12019     doc.ClearSelection2 True
12020     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12021     Set feature = InsertComponent("P01a", "block", transform, False)
12022     Remember "1", feature
12023     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12026     doc.ClearSelection2 True
12027     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12029     doc.ClearSelection2 True
12030     PickReference "block", "Origin", False
12031     PickReference "ring", "Origin", True
12032     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12033     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12034     Remember "2", feature
12035     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12038     doc.ClearSelection2 True
12039     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12041     doc.ClearSelection2 True
12042     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12043     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12044     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12045     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12046     Remember "3", feature
12047     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12050     doc.ClearSelection2 True
12051     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12053     doc.ClearSelection2 True
12054     PickReference "block", "Right", False
12055     PickReference "ring", "Right", True
12056     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
12057     If feature Is Nothing Then
12058         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12060         doc.ClearSelection2 True
12061         PickReference "block", "Right", False
12062         PickReference "ring", "Right", True
12063         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12064         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12066     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12067     Remember "4", feature
End Sub

Private Sub Build111()
    Dim feature As Object
    Dim transform As Variant
12073     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12076     doc.ClearSelection2 True
12077     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12078     Set feature = InsertComponent("P02a", "ring", transform, True)
12079     Remember "0", feature
12080     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12083     doc.ClearSelection2 True
12084     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12085     Set feature = InsertComponent("P01a", "block", transform, False)
12086     Remember "1", feature
12087     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12090     doc.ClearSelection2 True
12091     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12093     doc.ClearSelection2 True
12094     PickReference "block", "Origin", False
12095     PickReference "ring", "Origin", True
12096     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12097     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12098     Remember "2", feature
12099     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12102     doc.ClearSelection2 True
12103     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12105     doc.ClearSelection2 True
12106     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12107     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12108     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12109     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12110     Remember "3", feature
12111     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 180, ""min"": 0, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12114     doc.ClearSelection2 True
12115     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12117     doc.ClearSelection2 True
12118     PickReference "block", "Right", False
12119     PickReference "ring", "Right", True
12120     Set feature = TryMate("block-revolute-3", 0, "limits 0..3.14159", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 3.141592653589793#, 0.0#, False, False, 0)
12121     If feature Is Nothing Then
12122         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12124         doc.ClearSelection2 True
12125         PickReference "block", "Right", False
12126         PickReference "ring", "Right", True
12127         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12128         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12130     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12131     Remember "4", feature
End Sub

Private Sub Build112()
    Dim feature As Object
    Dim transform As Variant
12137     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12138     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12140     doc.ClearSelection2 True
12141     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12142     Set feature = InsertComponent("P01a", "block", transform, True)
12143     Remember "0", feature
12144     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12147     doc.ClearSelection2 True
12148     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12149     Set feature = InsertComponent("P01a", "block2", transform, False)
12150     Remember "1", feature
12151     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12154     doc.ClearSelection2 True
12155     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12157     doc.ClearSelection2 True
12158     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12159     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12160     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12161     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12162     Remember "2", feature
12163     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12166     doc.ClearSelection2 True
12167     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12169     doc.ClearSelection2 True
12170     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12171     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12172     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12173     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12174     Remember "3", feature
12175     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12178     doc.ClearSelection2 True
12179     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12181     doc.ClearSelection2 True
12182     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12183     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12184     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12185     If feature Is Nothing Then
12186         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12188         doc.ClearSelection2 True
12189         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12190         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12191         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12192         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12194     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12195     If PoseError("block2") > 0.00001 Then
12196         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12198         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12200         doc.ClearSelection2 True
12201         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12202         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12203         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12204         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12206             doc.ClearSelection2 True
12207             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12208             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12209             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12211         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12212         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12214     Remember "4", feature
End Sub

Private Sub Build113()
    Dim feature As Object
    Dim transform As Variant
12220     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12223     doc.ClearSelection2 True
12224     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12225     Set feature = InsertComponent("P01a", "block", transform, True)
12226     Remember "0", feature
12227     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12230     doc.ClearSelection2 True
12231     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.02#, 0.0#, 0.01#, 1, 0, 0, 0)
12232     Set feature = InsertComponent("P01a", "block2", transform, False)
12233     Remember "1", feature
12234     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12237     doc.ClearSelection2 True
12238     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12240     doc.ClearSelection2 True
12241     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12242     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12243     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12244     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12245     Remember "2", feature
12246     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12249     doc.ClearSelection2 True
12250     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12252     doc.ClearSelection2 True
12253     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12254     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12255     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12256     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12257     Remember "3", feature
12258     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
12259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12261     doc.ClearSelection2 True
12262     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12264     doc.ClearSelection2 True
12265     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12266     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12267     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12268     If feature Is Nothing Then
12269         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12271         doc.ClearSelection2 True
12272         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12273         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12274         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12275         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12277     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12278     If PoseError("block2") > 0.00001 Then
12279         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12281         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12283         doc.ClearSelection2 True
12284         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12285         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12286         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12287         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12289             doc.ClearSelection2 True
12290             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12291             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12292             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12294         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12295         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12297     Remember "4", feature
End Sub

Private Sub Build114()
    Dim feature As Object
    Dim transform As Variant
12303     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12306     doc.ClearSelection2 True
12307     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12308     Set feature = InsertComponent("P01a", "block", transform, True)
12309     Remember "0", feature
12310     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12313     doc.ClearSelection2 True
12314     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.01#, 1, 0, 0, 0)
12315     Set feature = InsertComponent("P01a", "block2", transform, False)
12316     Remember "1", feature
12317     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12320     doc.ClearSelection2 True
12321     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12323     doc.ClearSelection2 True
12324     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12325     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12326     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12327     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12328     Remember "2", feature
12329     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12332     doc.ClearSelection2 True
12333     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12335     doc.ClearSelection2 True
12336     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12337     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12338     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12339     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12340     Remember "3", feature
12341     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 40, ""min"": 0, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 40}, ""kind"": ""assembly""}"
12342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12344     doc.ClearSelection2 True
12345     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12347     doc.ClearSelection2 True
12348     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12349     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12350     Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04", 5, 0, False, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12351     If feature Is Nothing Then
12352         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12354         doc.ClearSelection2 True
12355         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12356         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12357         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12358         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12360     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12361     If PoseError("block2") > 0.00001 Then
12362         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12364         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12366         doc.ClearSelection2 True
12367         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12368         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12369         Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12370         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12372             doc.ClearSelection2 True
12373             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12374             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12375             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12377         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12378         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12380     Remember "4", feature
End Sub

Private Sub Build115()
    Dim feature As Object
    Dim transform As Variant
12386     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12389     doc.ClearSelection2 True
12390     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12391     Set feature = InsertComponent("P02a", "ring", transform, True)
12392     Remember "0", feature
12393     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12396     doc.ClearSelection2 True
12397     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12398     Set feature = InsertComponent("P01a", "block", transform, False)
12399     Remember "1", feature
12400     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12403     doc.ClearSelection2 True
12404     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12406     doc.ClearSelection2 True
12407     PickReference "block", "Origin", False
12408     PickReference "ring", "Right", True
12409     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12410     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
12411     Remember "2", feature
12412     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12415     doc.ClearSelection2 True
12416     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12418     doc.ClearSelection2 True
12419     PickReference "block", "Origin", False
12420     PickReference "ring", "Top", True
12421     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12422     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
12423     Remember "3", feature
12424     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12427     doc.ClearSelection2 True
12428     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12430     doc.ClearSelection2 True
12431     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12432     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12433     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12434     If feature Is Nothing Then
12435         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12437         doc.ClearSelection2 True
12438         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12439         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12440         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12441         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12443     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
12444     If PoseError("block") > 0.00001 Then
12445         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12447         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12449         doc.ClearSelection2 True
12450         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12451         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12452         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12453         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12455             doc.ClearSelection2 True
12456             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12457             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12458             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12460         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
12461         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12463     Remember "4", feature
End Sub

Private Sub Build116()
    Dim feature As Object
    Dim transform As Variant
12469     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12472     doc.ClearSelection2 True
12473     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12474     Set feature = InsertComponent("P02a", "ring", transform, True)
12475     Remember "0", feature
12476     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 35], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12479     doc.ClearSelection2 True
12480     transform = Array(0.707106781187#, 0.707106781187#, 0.0#, -0.707106781187#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.035#, 1, 0, 0, 0)
12481     Set feature = InsertComponent("P01a", "block", transform, False)
12482     Remember "1", feature
12483     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12486     doc.ClearSelection2 True
12487     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12489     doc.ClearSelection2 True
12490     PickReference "block", "Origin", False
12491     PickReference "ring", "Right", True
12492     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12493     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
12494     Remember "2", feature
12495     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12498     doc.ClearSelection2 True
12499     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12501     doc.ClearSelection2 True
12502     PickReference "block", "Origin", False
12503     PickReference "ring", "Top", True
12504     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12505     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
12506     Remember "3", feature
12507     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 35}, ""kind"": ""assembly""}"
12508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12510     doc.ClearSelection2 True
12511     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12513     doc.ClearSelection2 True
12514     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12515     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12516     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12517     If feature Is Nothing Then
12518         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12520         doc.ClearSelection2 True
12521         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12522         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12523         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12524         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12526     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
12527     If PoseError("block") > 0.00001 Then
12528         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12530         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12532         doc.ClearSelection2 True
12533         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12534         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12535         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12536         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12538             doc.ClearSelection2 True
12539             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12540             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12541             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12543         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
12544         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12546     Remember "4", feature
End Sub

Private Sub Build117()
    Dim feature As Object
    Dim transform As Variant
12552     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12555     doc.ClearSelection2 True
12556     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12557     Set feature = InsertComponent("P01a", "block", transform, True)
12558     Remember "0", feature
12559     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12562     doc.ClearSelection2 True
12563     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12564     Set feature = InsertComponent("P01a", "block2", transform, False)
12565     Remember "1", feature
12566     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12569     doc.ClearSelection2 True
12570     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12572     doc.ClearSelection2 True
12573     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12574     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12575     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12576     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12577     Remember "2", feature
12578     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12581     doc.ClearSelection2 True
12582     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12584     doc.ClearSelection2 True
12585     PickReference "block", "Right", False
12586     PickReference "block2", "Origin", True
12587     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12588     If feature Is Nothing Then
12589         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12591         doc.ClearSelection2 True
12592         PickReference "block", "Right", False
12593         PickReference "block2", "Origin", True
12594         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12595         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12597     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12598     If PoseError("block2") > 0.00001 Then
12599         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12601         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12603         doc.ClearSelection2 True
12604         PickReference "block", "Right", False
12605         PickReference "block2", "Origin", True
12606         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12607         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12609             doc.ClearSelection2 True
12610             PickReference "block", "Right", False
12611             PickReference "block2", "Origin", True
12612             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12614         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12615         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12617     Remember "3", feature
12618     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12621     doc.ClearSelection2 True
12622     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12624     doc.ClearSelection2 True
12625     PickReference "block", "Top", False
12626     PickReference "block2", "Origin", True
12627     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12628     If feature Is Nothing Then
12629         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12631         doc.ClearSelection2 True
12632         PickReference "block", "Top", False
12633         PickReference "block2", "Origin", True
12634         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12635         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12637     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12638     If PoseError("block2") > 0.00001 Then
12639         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12641         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12643         doc.ClearSelection2 True
12644         PickReference "block", "Top", False
12645         PickReference "block2", "Origin", True
12646         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12647         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12649             doc.ClearSelection2 True
12650             PickReference "block", "Top", False
12651             PickReference "block2", "Origin", True
12652             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12654         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12655         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12657     Remember "4", feature
12658     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
12659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12661     doc.ClearSelection2 True
12662     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12664     doc.ClearSelection2 True
12665     PickReference "block2", "Right", False
12666     PickReference "block", "Right", True
12667     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12668     If feature Is Nothing Then
12669         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12671         doc.ClearSelection2 True
12672         PickReference "block2", "Right", False
12673         PickReference "block", "Right", True
12674         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12675         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12677     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12678     Remember "5", feature
End Sub

Private Sub Build118()
    Dim feature As Object
    Dim transform As Variant
12684     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12687     doc.ClearSelection2 True
12688     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12689     Set feature = InsertComponent("P01a", "block", transform, True)
12690     Remember "0", feature
12691     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [15, 5, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12694     doc.ClearSelection2 True
12695     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.015#, 0.005#, 0.01#, 1, 0, 0, 0)
12696     Set feature = InsertComponent("P01a", "block2", transform, False)
12697     Remember "1", feature
12698     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12701     doc.ClearSelection2 True
12702     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12704     doc.ClearSelection2 True
12705     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12706     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12707     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12708     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12709     Remember "2", feature
12710     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 15}, ""kind"": ""assembly""}"
12711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12713     doc.ClearSelection2 True
12714     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12716     doc.ClearSelection2 True
12717     PickReference "block", "Right", False
12718     PickReference "block2", "Origin", True
12719     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12720     If feature Is Nothing Then
12721         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12723         doc.ClearSelection2 True
12724         PickReference "block", "Right", False
12725         PickReference "block2", "Origin", True
12726         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12727         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12729     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12730     If PoseError("block2") > 0.00001 Then
12731         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12733         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12735         doc.ClearSelection2 True
12736         PickReference "block", "Right", False
12737         PickReference "block2", "Origin", True
12738         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12739         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12741             doc.ClearSelection2 True
12742             PickReference "block", "Right", False
12743             PickReference "block2", "Origin", True
12744             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12746         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12747         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12749     Remember "3", feature
12750     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
12751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12753     doc.ClearSelection2 True
12754     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12756     doc.ClearSelection2 True
12757     PickReference "block", "Top", False
12758     PickReference "block2", "Origin", True
12759     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12760     If feature Is Nothing Then
12761         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12763         doc.ClearSelection2 True
12764         PickReference "block", "Top", False
12765         PickReference "block2", "Origin", True
12766         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12767         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12769     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12770     If PoseError("block2") > 0.00001 Then
12771         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12773         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12775         doc.ClearSelection2 True
12776         PickReference "block", "Top", False
12777         PickReference "block2", "Origin", True
12778         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12779         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12781             doc.ClearSelection2 True
12782             PickReference "block", "Top", False
12783             PickReference "block2", "Origin", True
12784             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12786         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12787         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12789     Remember "4", feature
12790     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12793     doc.ClearSelection2 True
12794     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12796     doc.ClearSelection2 True
12797     PickReference "block2", "Right", False
12798     PickReference "block", "Right", True
12799     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12800     If feature Is Nothing Then
12801         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12803         doc.ClearSelection2 True
12804         PickReference "block2", "Right", False
12805         PickReference "block", "Right", True
12806         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12807         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12809     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12810     Remember "5", feature
End Sub

Private Sub Build119()
    Dim feature As Object
    Dim transform As Variant
12816     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12819     doc.ClearSelection2 True
12820     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12821     Set feature = InsertComponent("P01a", "block", transform, True)
12822     Remember "0", feature
12823     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, -20, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12826     doc.ClearSelection2 True
12827     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.02#, -0.02#, 0.01#, 1, 0, 0, 0)
12828     Set feature = InsertComponent("P01a", "block2", transform, False)
12829     Remember "1", feature
12830     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12833     doc.ClearSelection2 True
12834     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12836     doc.ClearSelection2 True
12837     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12838     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12839     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12840     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12841     Remember "2", feature
12842     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
12843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12845     doc.ClearSelection2 True
12846     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12848     doc.ClearSelection2 True
12849     PickReference "block", "Right", False
12850     PickReference "block2", "Origin", True
12851     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12852     If feature Is Nothing Then
12853         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12855         doc.ClearSelection2 True
12856         PickReference "block", "Right", False
12857         PickReference "block2", "Origin", True
12858         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12859         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12861     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12862     If PoseError("block2") > 0.00001 Then
12863         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12865         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12867         doc.ClearSelection2 True
12868         PickReference "block", "Right", False
12869         PickReference "block2", "Origin", True
12870         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12871         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12873             doc.ClearSelection2 True
12874             PickReference "block", "Right", False
12875             PickReference "block2", "Origin", True
12876             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12878         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12879         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12881     Remember "3", feature
12882     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": -20}, ""kind"": ""assembly""}"
12883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12885     doc.ClearSelection2 True
12886     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12888     doc.ClearSelection2 True
12889     PickReference "block", "Top", False
12890     PickReference "block2", "Origin", True
12891     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12892     If feature Is Nothing Then
12893         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12895         doc.ClearSelection2 True
12896         PickReference "block", "Top", False
12897         PickReference "block2", "Origin", True
12898         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12899         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12901     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12902     If PoseError("block2") > 0.00001 Then
12903         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12905         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12907         doc.ClearSelection2 True
12908         PickReference "block", "Top", False
12909         PickReference "block2", "Origin", True
12910         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12911         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12913             doc.ClearSelection2 True
12914             PickReference "block", "Top", False
12915             PickReference "block2", "Origin", True
12916             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12918         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12919         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12921     Remember "4", feature
12922     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12925     doc.ClearSelection2 True
12926     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12928     doc.ClearSelection2 True
12929     PickReference "block2", "Right", False
12930     PickReference "block", "Right", True
12931     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12932     If feature Is Nothing Then
12933         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12935         doc.ClearSelection2 True
12936         PickReference "block2", "Right", False
12937         PickReference "block", "Right", True
12938         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12939         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12941     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12942     Remember "5", feature
End Sub

Private Sub Build120()
    Dim feature As Object
    Dim transform As Variant
12948     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12951     doc.ClearSelection2 True
12952     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12953     Set feature = InsertComponent("P01a", "block", transform, True)
12954     Remember "0", feature
12955     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12958     doc.ClearSelection2 True
12959     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12960     Set feature = InsertComponent("P16a", "pin", transform, False)
12961     Remember "1", feature
12962     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12965     doc.ClearSelection2 True
12966     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12968     doc.ClearSelection2 True
12969     PickReference "pin", "Origin", False
12970     PickReference "", "Origin", True
12971     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12972     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
12973     Remember "2", feature
End Sub

Private Sub Build121()
    Dim feature As Object
    Dim transform As Variant
12979     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12982     doc.ClearSelection2 True
12983     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12984     Set feature = InsertComponent("P01a", "block", transform, True)
12985     Remember "0", feature
12986     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""X"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12989     doc.ClearSelection2 True
12990     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12991     Set feature = InsertComponent("P16a", "pin", transform, False)
12992     Remember "1", feature
12993     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12996     doc.ClearSelection2 True
12997     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12999     doc.ClearSelection2 True
13000     PickReference "pin", "Origin", False
13001     PickReference "", "Origin", True
13002     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13003     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13004     Remember "2", feature
End Sub

Private Sub Build122()
    Dim feature As Object
    Dim transform As Variant
13010     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13013     doc.ClearSelection2 True
13014     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
13015     Set feature = InsertComponent("P01a", "block", transform, True)
13016     Remember "0", feature
13017     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""Y"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13020     doc.ClearSelection2 True
13021     transform = Array(0.707106781187#, 0.0#, -0.707106781187#, 0.0#, 1.0#, 0.0#, 0.707106781187#, 0.0#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13022     Set feature = InsertComponent("P16a", "pin", transform, False)
13023     Remember "1", feature
13024     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13027     doc.ClearSelection2 True
13028     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13030     doc.ClearSelection2 True
13031     PickReference "pin", "Origin", False
13032     PickReference "", "Origin", True
13033     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13034     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13035     Remember "2", feature
13036     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""plane"": ""Front""}, ""b"": {""plane"": ""Front""}, ""joint"": ""ball"", ""max"": 45, ""min"": 0, ""moving"": ""pin"", ""name"": ""pin-ball-2"", ""type"": ""limit_angle"", ""value"": 45}, ""kind"": ""assembly""}"
13037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13039     doc.ClearSelection2 True
13040     callInputs = "mate pin-ball-2 limit_angle a={""component"": ""pin"", ""plane"": ""Front""} b={""plane"": ""Front""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13042     doc.ClearSelection2 True
13043     PickReference "pin", "Front", False
13044     PickReference "", "Front", True
13045     Set feature = TryMate("pin-ball-2", 0, "limits 0..0.785398", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.0#, False, False, 0)
13046     If feature Is Nothing Then
13047         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13049         doc.ClearSelection2 True
13050         PickReference "pin", "Front", False
13051         PickReference "", "Front", True
13052         Set feature = TryMate("pin-ball-2", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
13053         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13055     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-2 (see the option lines of the log)"
13056     Remember "3", feature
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
13106     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13109     doc.ClearSelection2 True
13110     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13111     Set feature = InsertComponent("P01a", "block", transform, True)
13112     Remember "0", feature
13113     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13116     doc.ClearSelection2 True
13117     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13118     Set feature = InsertComponent("P16a", "pin", transform, False)
13119     Remember "1", feature
13120     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13123     doc.ClearSelection2 True
13124     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13125     Set feature = InsertComponent("P02a", "ring", transform, True)
13126     Remember "2", feature
13127     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13130     doc.ClearSelection2 True
13131     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13133     doc.ClearSelection2 True
13134     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13135     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13136     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13137     Remember "3", feature
End Sub

Private Sub Build135()
    Dim feature As Object
    Dim transform As Variant
13143     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13146     doc.ClearSelection2 True
13147     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13148     Set feature = InsertComponent("P01a", "block", transform, True)
13149     Remember "0", feature
13150     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13153     doc.ClearSelection2 True
13154     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13155     Set feature = InsertComponent("P16a", "pin", transform, False)
13156     Remember "1", feature
13157     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13160     doc.ClearSelection2 True
13161     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13162     Set feature = InsertComponent("P02a", "ring", transform, True)
13163     Remember "2", feature
13164     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13167     doc.ClearSelection2 True
13168     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13170     doc.ClearSelection2 True
13171     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13172     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13173     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13174     Remember "3", feature
13175     apiInputs = "op=4 inputs(mm)={""component"": ""pin"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
13176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13178     doc.ClearSelection2 True
13179     Set feature = components("pin")
    stepLabel = currentIdentity & ": SetSuppression2"
13181     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
13182     Remember "4", feature
End Sub

Private Sub Build136()
    Dim feature As Object
    Dim transform As Variant
13188     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13191     doc.ClearSelection2 True
13192     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13193     Set feature = InsertComponent("P01a", "block", transform, True)
13194     Remember "0", feature
13195     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13198     doc.ClearSelection2 True
13199     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13200     Set feature = InsertComponent("P16a", "pin", transform, False)
13201     Remember "1", feature
13202     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13205     doc.ClearSelection2 True
13206     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13207     Set feature = InsertComponent("P02a", "ring", transform, True)
13208     Remember "2", feature
13209     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13212     doc.ClearSelection2 True
13213     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13215     doc.ClearSelection2 True
13216     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13217     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13218     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13219     Remember "3", feature
13220     apiInputs = "op=4 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
13221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13223     doc.ClearSelection2 True
13224     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
13226     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
13227     Remember "4", feature
End Sub

Private Sub Build137()
    Dim feature As Object
    Dim transform As Variant
13233     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13236     doc.ClearSelection2 True
13237     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13238     Set feature = InsertComponent("P01a", "block", transform, True)
13239     Remember "0", feature
13240     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13243     doc.ClearSelection2 True
13244     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13245     Set feature = InsertComponent("P16a", "pin", transform, False)
13246     Remember "1", feature
13247     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13250     doc.ClearSelection2 True
13251     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13252     Set feature = InsertComponent("P02a", "ring", transform, True)
13253     Remember "2", feature
13254     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13257     doc.ClearSelection2 True
13258     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13260     doc.ClearSelection2 True
13261     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13262     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13263     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13264     RememberMate "pin_top"
13265     Remember "3", feature
13266     apiInputs = "op=4 inputs(mm)={""kind"": ""assembly"", ""mate"": ""pin_top"", ""suppressed"": true, ""type"": ""assembly""}"
13267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13269     doc.ClearSelection2 True
13270     SuppressMate "pin_top"
13271     Set feature = mateFeatures("pin_top")
13272     Remember "4", feature
End Sub

Private Sub Build138()

End Sub

Private Sub Build139()

End Sub

Private Sub Build140()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13287     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13290     doc.ClearSelection2 True
13291     StartSketch "XZ", Nothing, 0.0#
13292     p = LocalPoint(0.0#, 0.0#, 0.0#)
13293     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13294     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13296     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13297     EndEntity
13298     Require segment, "Sketch entity creation failed"
13299     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13303     doc.SketchManager.InsertSketch True
13304     Set feature = NewestFeature()
13305     Remember "axis_circle", feature
13306     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13309     doc.ClearSelection2 True
13310     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13311     Remember "curve", feature
13312     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13315     doc.ClearSelection2 True
13316     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13317     Remember "profile_plane", feature
13318     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13321     doc.ClearSelection2 True
13322     StartSketchOnFeature Ref("profile_plane")
13323     VerifyProfilePlane
13324     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13325     ProfileCentre p
13326     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13327     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13329     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13330     EndEntity
13331     Require segment, "Sketch entity creation failed"
13332     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13333     PierceCircle segment, Ref("curve")
13334     profileCircleRadius = 0.001#
13335     DiagCircleCentre segment
13336     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13338     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13340     doc.SketchManager.InsertSketch True
13341     Set feature = NewestFeature()
13342     Remember "profile", feature
13343     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13346     doc.ClearSelection2 True
13347     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13348     Remember "4", feature
End Sub

Private Sub Build141()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13355     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13358     doc.ClearSelection2 True
13359     StartSketch "XZ", Nothing, 0.0#
13360     p = LocalPoint(0.0#, 0.0#, 0.0#)
13361     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13362     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13364     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13365     EndEntity
13366     Require segment, "Sketch entity creation failed"
13367     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13369     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13371     doc.SketchManager.InsertSketch True
13372     Set feature = NewestFeature()
13373     Remember "axis_circle", feature
13374     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13377     doc.ClearSelection2 True
13378     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13379     Remember "curve", feature
13380     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13383     doc.ClearSelection2 True
13384     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13385     Remember "profile_plane", feature
13386     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13389     doc.ClearSelection2 True
13390     StartSketchOnFeature Ref("profile_plane")
13391     VerifyProfilePlane
13392     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13393     ProfileCentre p
13394     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13395     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13397     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13398     EndEntity
13399     Require segment, "Sketch entity creation failed"
13400     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13401     PierceCircle segment, Ref("curve")
13402     profileCircleRadius = 0.001#
13403     DiagCircleCentre segment
13404     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13406     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13408     doc.SketchManager.InsertSketch True
13409     Set feature = NewestFeature()
13410     Remember "profile", feature
13411     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13414     doc.ClearSelection2 True
13415     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13416     Remember "4", feature
End Sub

Private Sub Build142()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13423     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13426     doc.ClearSelection2 True
13427     StartSketch "XZ", Nothing, 0.0#
13428     p = LocalPoint(0.0#, 0.0#, 0.0#)
13429     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13430     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13432     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13433     EndEntity
13434     Require segment, "Sketch entity creation failed"
13435     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13437     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13439     doc.SketchManager.InsertSketch True
13440     Set feature = NewestFeature()
13441     Remember "axis_circle", feature
13442     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13445     doc.ClearSelection2 True
13446     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13447     Remember "curve", feature
13448     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13451     doc.ClearSelection2 True
13452     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13453     Remember "profile_plane", feature
13454     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13457     doc.ClearSelection2 True
13458     StartSketchOnFeature Ref("profile_plane")
13459     VerifyProfilePlane
13460     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13461     ProfileCentre p
13462     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13463     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13465     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13466     EndEntity
13467     Require segment, "Sketch entity creation failed"
13468     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13469     PierceCircle segment, Ref("curve")
13470     profileCircleRadius = 0.001#
13471     DiagCircleCentre segment
13472     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13474     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13476     doc.SketchManager.InsertSketch True
13477     Set feature = NewestFeature()
13478     Remember "profile", feature
13479     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13482     doc.ClearSelection2 True
13483     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13484     Remember "4", feature
End Sub

Private Sub Build143()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13491     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13494     doc.ClearSelection2 True
13495     StartSketch "XZ", Nothing, 0.0#
13496     p = LocalPoint(0.0#, 0.0#, 0.0#)
13497     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13498     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13500     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13501     EndEntity
13502     Require segment, "Sketch entity creation failed"
13503     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13505     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13507     doc.SketchManager.InsertSketch True
13508     Set feature = NewestFeature()
13509     Remember "axis_circle", feature
13510     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13513     doc.ClearSelection2 True
13514     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13515     Remember "curve", feature
13516     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13519     doc.ClearSelection2 True
13520     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13521     Remember "profile_plane", feature
13522     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13525     doc.ClearSelection2 True
13526     StartSketchOnFeature Ref("profile_plane")
13527     VerifyProfilePlane
13528     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13529     ProfileCentre p
13530     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13531     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13533     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13534     EndEntity
13535     Require segment, "Sketch entity creation failed"
13536     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13537     PierceCircle segment, Ref("curve")
13538     profileCircleRadius = 0.001#
13539     DiagCircleCentre segment
13540     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13542     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13544     doc.SketchManager.InsertSketch True
13545     Set feature = NewestFeature()
13546     Remember "profile", feature
13547     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13550     doc.ClearSelection2 True
13551     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13552     Remember "4", feature
End Sub

Private Sub Build144()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13559     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13562     doc.ClearSelection2 True
13563     StartSketch "XZ", Nothing, 0.0#
13564     p = LocalPoint(0.0#, 0.0#, 0.0#)
13565     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13566     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13568     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13569     EndEntity
13570     Require segment, "Sketch entity creation failed"
13571     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13573     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13575     doc.SketchManager.InsertSketch True
13576     Set feature = NewestFeature()
13577     Remember "axis_circle", feature
13578     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13581     doc.ClearSelection2 True
13582     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13583     Remember "curve", feature
13584     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13587     doc.ClearSelection2 True
13588     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13589     Remember "profile_plane", feature
13590     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13593     doc.ClearSelection2 True
13594     StartSketchOnFeature Ref("profile_plane")
13595     VerifyProfilePlane
13596     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13597     ProfileCentre p
13598     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13599     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13601     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13602     EndEntity
13603     Require segment, "Sketch entity creation failed"
13604     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13605     PierceCircle segment, Ref("curve")
13606     profileCircleRadius = 0.001#
13607     DiagCircleCentre segment
13608     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13610     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13612     doc.SketchManager.InsertSketch True
13613     Set feature = NewestFeature()
13614     Remember "profile", feature
13615     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13618     doc.ClearSelection2 True
13619     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13620     Remember "4", feature
End Sub

Private Sub Build145()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13627     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13630     doc.ClearSelection2 True
13631     StartSketch "XZ", Nothing, 0.0#
13632     p = LocalPoint(0.0#, 0.0#, 0.0#)
13633     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13634     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13636     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13637     EndEntity
13638     Require segment, "Sketch entity creation failed"
13639     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13641     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13643     doc.SketchManager.InsertSketch True
13644     Set feature = NewestFeature()
13645     Remember "axis_circle", feature
13646     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13649     doc.ClearSelection2 True
13650     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
13651     Remember "curve", feature
13652     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13655     doc.ClearSelection2 True
13656     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13657     Remember "profile_plane", feature
13658     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13661     doc.ClearSelection2 True
13662     StartSketchOnFeature Ref("profile_plane")
13663     VerifyProfilePlane
13664     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13665     ProfileCentre p
13666     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13667     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13669     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13670     EndEntity
13671     Require segment, "Sketch entity creation failed"
13672     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13673     PierceCircle segment, Ref("curve")
13674     profileCircleRadius = 0.001#
13675     DiagCircleCentre segment
13676     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13680     doc.SketchManager.InsertSketch True
13681     Set feature = NewestFeature()
13682     Remember "profile", feature
13683     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13686     doc.ClearSelection2 True
13687     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13688     Remember "4", feature
End Sub

Private Sub Build146()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13695     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13698     doc.ClearSelection2 True
13699     StartSketch "XZ", Nothing, 0.0#
13700     p = LocalPoint(0.0#, 0.0#, 0.0#)
13701     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13702     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13704     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13705     EndEntity
13706     Require segment, "Sketch entity creation failed"
13707     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13709     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13711     doc.SketchManager.InsertSketch True
13712     Set feature = NewestFeature()
13713     Remember "axis_circle", feature
13714     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
13715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13717     doc.ClearSelection2 True
13718     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13719     Remember "curve", feature
13720     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13721     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13723     doc.ClearSelection2 True
13724     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13725     Remember "profile_plane", feature
13726     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13729     doc.ClearSelection2 True
13730     StartSketchOnFeature Ref("profile_plane")
13731     VerifyProfilePlane
13732     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13733     ProfileCentre p
13734     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13735     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13737     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13738     EndEntity
13739     Require segment, "Sketch entity creation failed"
13740     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13741     PierceCircle segment, Ref("curve")
13742     profileCircleRadius = 0.001#
13743     DiagCircleCentre segment
13744     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13748     doc.SketchManager.InsertSketch True
13749     Set feature = NewestFeature()
13750     Remember "profile", feature
13751     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13754     doc.ClearSelection2 True
13755     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13756     Remember "4", feature
End Sub

Private Sub Build147()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13766     doc.ClearSelection2 True
13767     StartSketch "XZ", Nothing, 0.0#
13768     p = LocalPoint(0.0#, 0.0#, 0.0#)
13769     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13770     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13772     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13773     EndEntity
13774     Require segment, "Sketch entity creation failed"
13775     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13777     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13779     doc.SketchManager.InsertSketch True
13780     Set feature = NewestFeature()
13781     Remember "axis_circle", feature
13782     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13785     doc.ClearSelection2 True
13786     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
13787     Remember "curve", feature
13788     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13791     doc.ClearSelection2 True
13792     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13793     Remember "profile_plane", feature
13794     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13797     doc.ClearSelection2 True
13798     StartSketchOnFeature Ref("profile_plane")
13799     VerifyProfilePlane
13800     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13801     ProfileCentre p
13802     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13803     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13805     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13806     EndEntity
13807     Require segment, "Sketch entity creation failed"
13808     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13809     PierceCircle segment, Ref("curve")
13810     profileCircleRadius = 0.001#
13811     DiagCircleCentre segment
13812     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13814     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13816     doc.SketchManager.InsertSketch True
13817     Set feature = NewestFeature()
13818     Remember "profile", feature
13819     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13822     doc.ClearSelection2 True
13823     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13824     Remember "4", feature
End Sub

Private Sub Build148()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
13833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13836     doc.ClearSelection2 True
13837     StartSketch "XZ", Nothing, 0.0#
13838     p = LocalPoint(0.0#, 0.0#, 0.0#)
13839     q = LocalPoint(0.04#, 0.0#, 0.0#)
13840     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13841     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13843     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13844     EndEntity
13845     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13847     segment.ConstructionGeometry = False
13848     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13849     p = LocalPoint(0.04#, 0.0#, 0.0#)
13850     q = LocalPoint(0.04#, 0.0#, 0.005#)
13851     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13852     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13854     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13855     EndEntity
13856     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13858     segment.ConstructionGeometry = False
13859     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13860     p = LocalPoint(0.04#, 0.0#, 0.005#)
13861     q = LocalPoint(0.005#, 0.0#, 0.005#)
13862     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13863     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13865     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13866     EndEntity
13867     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13869     segment.ConstructionGeometry = False
13870     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13871     p = LocalPoint(0.005#, 0.0#, 0.005#)
13872     q = LocalPoint(0.005#, 0.0#, 0.03#)
13873     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13874     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13876     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13877     EndEntity
13878     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13880     segment.ConstructionGeometry = False
13881     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13882     p = LocalPoint(0.005#, 0.0#, 0.03#)
13883     q = LocalPoint(0.0#, 0.0#, 0.03#)
13884     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13885     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13887     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13888     EndEntity
13889     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13891     segment.ConstructionGeometry = False
13892     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13893     p = LocalPoint(0.0#, 0.0#, 0.03#)
13894     q = LocalPoint(0.0#, 0.0#, 0.0#)
13895     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13896     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13898     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13899     EndEntity
13900     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13902     segment.ConstructionGeometry = False
13903     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13905     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13907     doc.SketchManager.InsertSketch True
13908     Set feature = NewestFeature()
13909     Remember "0", feature
13910     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
13911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13913     doc.ClearSelection2 True
13914     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
13916     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
13918     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
13919     Remember "1", feature
13920     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
13921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13923     doc.ClearSelection2 True
13924     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
13925     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
13927     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
13928     Remember "2", feature
End Sub

Private Sub Build149()
    Dim feature As Object
13933     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
13934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13936     doc.ClearSelection2 True
13937     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
13938     Set feature = doc
13939     Remember "0", feature
End Sub
