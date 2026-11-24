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
271     For i = 0 To 152 - 1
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
673     For i = 0 To 152 - 1
    stepLabel = currentIdentity & ": Exists"
675         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
677     If found = 0 Then
678         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
679         Exit Sub
    End If
681     Do
682         changed = False
683         For i = 0 To 152 - 1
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
        Case 134: DesignId = "A24a"
        Case 135: DesignId = "A24b"
        Case 136: DesignId = "A25a"
        Case 137: DesignId = "A25b"
        Case 138: DesignId = "A25c"
        Case 139: DesignId = "A25d"
        Case 140: DesignId = "A26a"
        Case 141: DesignId = "A26b"
        Case 142: DesignId = "W01a"
        Case 143: DesignId = "W01b"
        Case 144: DesignId = "W01c"
        Case 145: DesignId = "W01d"
        Case 146: DesignId = "W01e"
        Case 147: DesignId = "W01f"
        Case 148: DesignId = "W01g"
        Case 149: DesignId = "W01h"
        Case 150: DesignId = "D04a"
        Case 151: DesignId = "D05a"
    End Select
End Function

Private Function Unsupported(ByVal index As Long) As String
5191     Select Case index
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
        Case 134: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: flexible subassembly)"
        Case 135: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: flexible subassembly)"
        Case 136: Unsupported = ""
        Case 137: Unsupported = ""
        Case 138: Unsupported = ""
        Case 139: Unsupported = ""
        Case 140: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: part configurations)"
        Case 141: Unsupported = "the SolidWorks emitter does not build this recipe yet (lane 2 of the A11 to A26 work: part configurations)"
        Case 142: Unsupported = ""
        Case 143: Unsupported = ""
        Case 144: Unsupported = ""
        Case 145: Unsupported = ""
        Case 146: Unsupported = ""
        Case 147: Unsupported = ""
        Case 148: Unsupported = ""
        Case 149: Unsupported = ""
        Case 150: Unsupported = ""
        Case 151: Unsupported = ""
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
5348     Select Case index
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
5360     Select Case index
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
        Case 150: Build150
        Case 151: Build151
    End Select
End Sub

Private Sub VerifyDesign(ByVal index As Long)
5517     checkFailures = ""
5518     checkReport = ""
5519     Select Case index
        Case 0
5521             ExpectVolume 6000.0#
5522             ExpectBound 0, -1, -10.0#
5523             ExpectBound 1, -1, -15.0#
5524             ExpectBound 2, -1, 0.0#
5525             ExpectBound 0, 1, 10.0#
5526             ExpectBound 1, 1, 15.0#
5527             ExpectBound 2, 1, 10.0#
        Case 1
5529             ExpectVolume 7200.0#
5530             ExpectBound 0, -1, -10.0#
5531             ExpectBound 1, -1, -15.0#
5532             ExpectBound 2, -1, 0.0#
5533             ExpectBound 0, 1, 10.0#
5534             ExpectBound 1, 1, 15.0#
5535             ExpectBound 2, 1, 12.0#
        Case 2
5537             ExpectVolume 62831.85#
5538             ExpectBound 0, -1, -30.0#
5539             ExpectBound 1, -1, -30.0#
5540             ExpectBound 2, -1, 0.0#
5541             ExpectBound 0, 1, 30.0#
5542             ExpectBound 1, 1, 30.0#
5543             ExpectBound 2, 1, 40.0#
        Case 3
5545             ExpectVolume 47123.89#
5546             ExpectBound 2, -1, 0.0#
5547             ExpectBound 2, 1, 40.0#
        Case 4
5549             ExpectVolume 5803.65#
5550             ExpectBound 0, -1, -10.0#
5551             ExpectBound 1, -1, -15.0#
5552             ExpectBound 2, -1, 0.0#
5553             ExpectBound 0, 1, 10.0#
5554             ExpectBound 1, 1, 15.0#
5555             ExpectBound 2, 1, 10.0#
        Case 5
5557             ExpectVolume 5671.7#
5558             ExpectBound 0, -1, -10.0#
5559             ExpectBound 1, -1, -15.0#
5560             ExpectBound 2, -1, 0.0#
5561             ExpectBound 0, 1, 10.0#
5562             ExpectBound 1, 1, 15.0#
5563             ExpectBound 2, 1, 10.0#
        Case 6
5565             ExpectVolume 5991.42#
5566             ExpectBound 0, -1, -10.0#
5567             ExpectBound 1, -1, -15.0#
5568             ExpectBound 2, -1, 0.0#
5569             ExpectBound 0, 1, 10.0#
5570             ExpectBound 1, 1, 15.0#
5571             ExpectBound 2, 1, 10.0#
        Case 7
5573             ExpectVolume 5980.69#
5574             ExpectBound 0, -1, -10.0#
5575             ExpectBound 1, -1, -15.0#
5576             ExpectBound 2, -1, 0.0#
5577             ExpectBound 0, 1, 10.0#
5578             ExpectBound 1, 1, 15.0#
5579             ExpectBound 2, 1, 10.0#
        Case 8
5581             ExpectVolume 5982.83#
5582             ExpectBound 0, -1, -10.0#
5583             ExpectBound 1, -1, -15.0#
5584             ExpectBound 2, -1, 0.0#
5585             ExpectBound 0, 1, 10.0#
5586             ExpectBound 1, 1, 15.0#
5587             ExpectBound 2, 1, 10.0#
        Case 9
5589             ExpectBound 0, -1, -10.0#
5590             ExpectBound 1, -1, -15.0#
5591             ExpectBound 2, -1, 0.0#
5592             ExpectBound 0, 1, 10.0#
5593             ExpectBound 1, 1, 15.0#
5594             ExpectBound 2, 1, 10.0#
        Case 10
5596             ExpectBound 0, -1, -10.0#
5597             ExpectBound 1, -1, -15.0#
5598             ExpectBound 2, -1, 0.0#
5599             ExpectBound 0, 1, 10.0#
5600             ExpectBound 1, 1, 15.0#
5601             ExpectBound 2, 1, 10.0#
        Case 11
5603             ExpectVolume 5990.0#
5604             ExpectBound 0, -1, -10.0#
5605             ExpectBound 1, -1, -15.0#
5606             ExpectBound 2, -1, 0.0#
5607             ExpectBound 0, 1, 10.0#
5608             ExpectBound 1, 1, 15.0#
5609             ExpectBound 2, 1, 10.0#
        Case 12
5611             ExpectVolume 5977.5#
5612             ExpectBound 0, -1, -10.0#
5613             ExpectBound 1, -1, -15.0#
5614             ExpectBound 2, -1, 0.0#
5615             ExpectBound 0, 1, 10.0#
5616             ExpectBound 1, 1, 15.0#
5617             ExpectBound 2, 1, 10.0#
        Case 13
5619             ExpectVolume 5980.0#
5620             ExpectBound 0, -1, -10.0#
5621             ExpectBound 1, -1, -15.0#
5622             ExpectBound 2, -1, 0.0#
5623             ExpectBound 0, 1, 10.0#
5624             ExpectBound 1, 1, 15.0#
5625             ExpectBound 2, 1, 10.0#
        Case 14
5627             ExpectVolume 5980.0#
5628             ExpectBound 0, -1, -10.0#
5629             ExpectBound 1, -1, -15.0#
5630             ExpectBound 2, -1, 0.0#
5631             ExpectBound 0, 1, 10.0#
5632             ExpectBound 1, 1, 15.0#
5633             ExpectBound 2, 1, 10.0#
        Case 15
5635             ExpectVolume 5976.91#
5636             ExpectBound 0, -1, -10.0#
5637             ExpectBound 1, -1, -15.0#
5638             ExpectBound 2, -1, 0.0#
5639             ExpectBound 0, 1, 10.0#
5640             ExpectBound 1, 1, 15.0#
5641             ExpectBound 2, 1, 10.0#
        Case 16
5643             ExpectVolume 5976.91#
5644             ExpectBound 0, -1, -10.0#
5645             ExpectBound 1, -1, -15.0#
5646             ExpectBound 2, -1, 0.0#
5647             ExpectBound 0, 1, 10.0#
5648             ExpectBound 1, 1, 15.0#
5649             ExpectBound 2, 1, 10.0#
        Case 17
5651             ExpectVolume 2098.5#
5652             ExpectBound 0, -1, -10.0#
5653             ExpectBound 1, -1, -15.0#
5654             ExpectBound 2, -1, 0.0#
5655             ExpectBound 0, 1, 10.0#
5656             ExpectBound 1, 1, 15.0#
5657             ExpectBound 2, 1, 10.0#
        Case 18
5659             ExpectVolume 2672.0#
5660             ExpectBound 0, -1, -10.0#
5661             ExpectBound 1, -1, -15.0#
5662             ExpectBound 2, -1, 0.0#
5663             ExpectBound 0, 1, 10.0#
5664             ExpectBound 1, 1, 15.0#
5665             ExpectBound 2, 1, 10.0#
        Case 19
5667             ExpectVolume 11623.01#
5668             ExpectBound 0, -1, 0.0#
5669             ExpectBound 1, -1, 0.0#
5670             ExpectBound 2, -1, 0.0#
5671             ExpectBound 0, 1, 60.0#
5672             ExpectBound 1, 1, 40.0#
5673             ExpectBound 2, 1, 5.0#
        Case 20
5675             ExpectVolume 11497.35#
5676             ExpectBound 0, -1, 0.0#
5677             ExpectBound 1, -1, 0.0#
5678             ExpectBound 2, -1, 0.0#
5679             ExpectBound 0, 1, 60.0#
5680             ExpectBound 1, 1, 40.0#
5681             ExpectBound 2, 1, 5.0#
        Case 21
5683             ExpectVolume 13288.94#
5684             ExpectBound 0, -1, -30.0#
5685             ExpectBound 1, -1, -30.0#
5686             ExpectBound 2, -1, 0.0#
5687             ExpectBound 0, 1, 30.0#
5688             ExpectBound 1, 1, 30.0#
5689             ExpectBound 2, 1, 5.0#
        Case 22
5691             ExpectVolume 13006.19#
5692             ExpectBound 0, -1, -30.0#
5693             ExpectBound 1, -1, -30.0#
5694             ExpectBound 2, -1, 0.0#
5695             ExpectBound 0, 1, 30.0#
5696             ExpectBound 1, 1, 30.0#
5697             ExpectBound 2, 1, 5.0#
        Case 23
5699             ExpectVolume 6250.0#
5700             ExpectBound 0, -1, -10.0#
5701             ExpectBound 1, -1, -20.0#
5702             ExpectBound 2, -1, 0.0#
5703             ExpectBound 0, 1, 10.0#
5704             ExpectBound 1, 1, 20.0#
5705             ExpectBound 2, 1, 10.0#
        Case 24
5707             ExpectVolume 6300.0#
5708             ExpectBound 0, -1, -10.0#
5709             ExpectBound 1, -1, -20.0#
5710             ExpectBound 2, -1, 0.0#
5711             ExpectBound 0, 1, 10.0#
5712             ExpectBound 1, 1, 20.0#
5713             ExpectBound 2, 1, 10.0#
        Case 25
5715             ExpectVolume 825.71#
        Case 26
5717             ExpectVolume 1290.17#
        Case 27
5719             ExpectBound 0, -1, -10.0#
5720             ExpectBound 1, -1, -10.0#
5721             ExpectBound 2, -1, 0.0#
5722             ExpectBound 0, 1, 10.0#
5723             ExpectBound 1, 1, 10.0#
5724             ExpectBound 2, 1, 30.0#
        Case 28
5726             ExpectBound 0, -1, -10.0#
5727             ExpectBound 1, -1, -10.0#
5728             ExpectBound 2, -1, 0.0#
5729             ExpectBound 0, 1, 10.0#
5730             ExpectBound 1, 1, 10.0#
5731             ExpectBound 2, 1, 40.0#
        Case 29
5733             ExpectVolume 6000.0#
5734             ExpectSize 0, 20.0#
5735             ExpectSize 1, 30.0#
5736             ExpectSize 2, 10.0#
        Case 30
5738             ExpectVolume 9375.0#
5739             ExpectSize 0, 25.0#
5740             ExpectSize 1, 30.0#
5741             ExpectSize 2, 12.5#
        Case 31
5743             ExpectVolume 392.7#
5744             ExpectBound 0, -1, -5.0#
5745             ExpectBound 1, -1, -5.0#
5746             ExpectBound 2, -1, 15.0#
5747             ExpectBound 0, 1, 5.0#
5748             ExpectBound 1, 1, 5.0#
5749             ExpectBound 2, 1, 20.0#
        Case 32
5751             ExpectVolume 392.7#
5752             ExpectBound 0, -1, -5.0#
5753             ExpectBound 1, -1, -5.0#
5754             ExpectBound 2, -1, 20.0#
5755             ExpectBound 0, 1, 5.0#
5756             ExpectBound 1, 1, 5.0#
5757             ExpectBound 2, 1, 25.0#
        Case 33
5759             ExpectVolume 299.43#
        Case 34
5761             ExpectVolume 318.09#
        Case 35
5763             ExpectVolume 6000.0#
5764             ExpectBound 0, -1, -10.0#
5765             ExpectBound 1, -1, -15.0#
5766             ExpectBound 2, -1, 0.0#
5767             ExpectBound 0, 1, 10.0#
5768             ExpectBound 1, 1, 15.0#
5769             ExpectBound 2, 1, 10.0#
        Case 36
5771             ExpectVolume 6000.0#
5772             ExpectBound 0, -1, -10.0#
5773             ExpectBound 1, -1, -15.0#
5774             ExpectBound 2, -1, 0.0#
5775             ExpectBound 0, 1, 10.0#
5776             ExpectBound 1, 1, 15.0#
5777             ExpectBound 2, 1, 10.0#
        Case 37
5779             ExpectVolume 392.7#
5780             ExpectSize 0, 5.0#
5781             ExpectSize 1, 5.0#
5782             ExpectSize 2, 20.0#
        Case 38
5784             ExpectVolume 12000.0#
5785             ExpectBound 0, -1, 0.0#
5786             ExpectBound 1, -1, 0.0#
5787             ExpectBound 2, -1, 0.0#
5788             ExpectBound 0, 1, 100.0#
5789             ExpectBound 1, 1, 60.0#
5790             ExpectBound 2, 1, 2.0#
5791             ExpectSheet "bend_radius", 1.0#
5792             ExpectSheet "k_factor", 0.44#
5793             ExpectSheet "thickness", 2.0#
        Case 39
5795             ExpectVolume 15000.0#
5796             ExpectBound 0, -1, 0.0#
5797             ExpectBound 1, -1, 0.0#
5798             ExpectBound 2, -1, 0.0#
5799             ExpectBound 0, 1, 100.0#
5800             ExpectBound 1, 1, 60.0#
5801             ExpectBound 2, 1, 2.5#
5802             ExpectSheet "bend_radius", 1.0#
5803             ExpectSheet "k_factor", 0.44#
5804             ExpectSheet "thickness", 2.5#
        Case 40
5806             ExpectVolume 15428.32#
5807             ExpectBound 0, -1, 0.0#
5808             ExpectBound 1, -1, 0.0#
5809             ExpectBound 2, -1, 0.0#
5810             ExpectBound 0, 1, 100.0#
5811             ExpectBound 2, 1, 20.0#
5812             ExpectSheet "bend_radius", 1.0#
5813             ExpectSheet "k_factor", 0.44#
5814             ExpectSheet "thickness", 2.0#
        Case 41
5816             ExpectVolume 16428.32#
5817             ExpectBound 0, -1, 0.0#
5818             ExpectBound 1, -1, 0.0#
5819             ExpectBound 2, -1, 0.0#
5820             ExpectBound 0, 1, 100.0#
5821             ExpectBound 2, 1, 25.0#
5822             ExpectSheet "bend_radius", 1.0#
5823             ExpectSheet "k_factor", 0.44#
5824             ExpectSheet "thickness", 2.0#
        Case 42
5826             ExpectSheet "bend_radius", 1.0#
5827             ExpectSheet "k_factor", 0.44#
5828             ExpectSheet "thickness", 2.0#
        Case 43
5830             ExpectSheet "bend_radius", 1.0#
5831             ExpectSheet "k_factor", 0.44#
5832             ExpectSheet "thickness", 2.0#
        Case 44
5834             ExpectSheet "bend_radius", 1.0#
5835             ExpectSheet "k_factor", 0.44#
5836             ExpectSheet "thickness", 2.0#
        Case 45
5838             ExpectBound 0, -1, 0.0#
5839             ExpectBound 1, -1, 0.0#
5840             ExpectBound 2, -1, 0.0#
5841             ExpectBound 0, 1, 100.0#
5842             ExpectBound 2, 1, 20.0#
5843             ExpectSheet "bend_radius", 1.0#
5844             ExpectSheet "k_factor", 0.44#
5845             ExpectSheet "thickness", 2.0#
        Case 46
5847             ExpectBound 0, -1, 0.0#
5848             ExpectBound 1, -1, 0.0#
5849             ExpectBound 2, -1, 0.0#
5850             ExpectBound 0, 1, 100.0#
5851             ExpectBound 2, 1, 20.0#
5852             ExpectSheet "bend_radius", 1.0#
5853             ExpectSheet "k_factor", 0.44#
5854             ExpectSheet "thickness", 2.0#
        Case 47
5856             ExpectVolume 15428.32#
5857             ExpectBound 0, -1, 0.0#
5858             ExpectBound 1, -1, 0.0#
5859             ExpectBound 2, -1, 0.0#
5860             ExpectBound 0, 1, 100.0#
5861             ExpectBound 2, 1, 20.0#
5862             ExpectSheet "bend_radius", 1.0#
5863             ExpectSheet "k_factor", 0.44#
5864             ExpectSheet "thickness", 2.0#
        Case 49
5866             ExpectVolume 15342.48#
5867             ExpectBound 0, -1, 0.0#
5868             ExpectBound 1, -1, 0.0#
5869             ExpectBound 2, -1, 0.0#
5870             ExpectBound 0, 1, 100.0#
5871             ExpectBound 2, 1, 20.0#
5872             ExpectSheet "bend_radius", 2.0#
5873             ExpectSheet "k_factor", 0.3#
5874             ExpectSheet "thickness", 2.0#
        Case 50
5876             ExpectBound 0, -1, 0.0#
5877             ExpectBound 1, -1, 0.0#
5878             ExpectBound 2, -1, 0.0#
5879             ExpectBound 2, 1, 20.0#
5880             ExpectSheet "bend_radius", 1.0#
5881             ExpectSheet "k_factor", 0.44#
5882             ExpectSheet "thickness", 2.0#
        Case 51
5884             ExpectBound 0, -1, 0.0#
5885             ExpectBound 1, -1, 0.0#
5886             ExpectBound 2, -1, 0.0#
5887             ExpectBound 2, 1, 20.0#
5888             ExpectSheet "bend_radius", 1.0#
5889             ExpectSheet "k_factor", 0.44#
5890             ExpectSheet "thickness", 2.0#
        Case 52
5892             ExpectBound 0, -1, 0.0#
5893             ExpectBound 1, -1, 0.0#
5894             ExpectBound 2, -1, 0.0#
5895             ExpectBound 2, 1, 20.0#
5896             ExpectSheet "bend_radius", 1.0#
5897             ExpectSheet "k_factor", 0.44#
5898             ExpectSheet "thickness", 2.0#
        Case 53
5900             ExpectBound 0, -1, 0.0#
5901             ExpectBound 1, -1, 0.0#
5902             ExpectBound 2, -1, 0.0#
5903             ExpectBound 2, 1, 20.0#
5904             ExpectSheet "bend_radius", 1.0#
5905             ExpectSheet "k_factor", 0.44#
5906             ExpectSheet "thickness", 2.0#
        Case 54
5908             ExpectBound 0, -1, 0.0#
5909             ExpectBound 1, -1, 0.0#
5910             ExpectBound 2, -1, 0.0#
5911             ExpectBound 2, 1, 20.0#
5912             ExpectSheet "bend_radius", 1.0#
5913             ExpectSheet "k_factor", 0.44#
5914             ExpectSheet "thickness", 2.0#
        Case 55
5916             ExpectBound 0, -1, 0.0#
5917             ExpectBound 1, -1, 0.0#
5918             ExpectBound 2, -1, 0.0#
5919             ExpectBound 2, 1, 20.0#
5920             ExpectSheet "bend_radius", 1.0#
5921             ExpectSheet "k_factor", 0.44#
5922             ExpectSheet "thickness", 2.0#
        Case 56
5924             ExpectVolume 16970.8#
5925             ExpectSheet "bend_radius", 1.0#
5926             ExpectSheet "k_factor", 0.44#
5927             ExpectSheet "thickness", 2.0#
        Case 57
5929             ExpectVolume 17027.88#
5930             ExpectSheet "bend_radius", 1.0#
5931             ExpectSheet "k_factor", 0.44#
5932             ExpectSheet "thickness", 2.0#
        Case 61
5934             ExpectVolume 16970.8#
5935             ExpectSheet "bend_radius", 1.0#
5936             ExpectSheet "k_factor", 0.44#
5937             ExpectSheet "thickness", 2.0#
        Case 62
5939             ExpectSheet "bend_radius", 1.0#
5940             ExpectSheet "k_factor", 0.44#
5941             ExpectSheet "thickness", 2.0#
        Case 63
5943             ExpectBound 0, -1, 0.0#
5944             ExpectBound 1, -1, 0.0#
5945             ExpectBound 2, -1, 0.0#
5946             ExpectBound 2, 1, 20.0#
5947             ExpectSheet "bend_radius", 1.0#
5948             ExpectSheet "k_factor", 0.44#
5949             ExpectSheet "thickness", 2.0#
        Case 64
5951             ExpectVolume 15428.32#
5952             ExpectSheet "bend_radius", 1.0#
5953             ExpectSheet "k_factor", 0.44#
5954             ExpectSheet "thickness", 2.0#
        Case 65
5956             ExpectVolume 15428.32#
5957             ExpectSheet "bend_radius", 1.0#
5958             ExpectSheet "k_factor", 0.44#
5959             ExpectSheet "thickness", 2.0#
        Case 66
5961             ExpectVolume 15428.32#
5962             ExpectSheet "bend_radius", 1.0#
5963             ExpectSheet "k_factor", 0.44#
5964             ExpectSheet "thickness", 2.0#
        Case 67
5966             ExpectVolume 15428.32#
5967             ExpectSheet "bend_radius", 1.0#
5968             ExpectSheet "k_factor", 0.44#
5969             ExpectSheet "thickness", 2.0#
        Case 68
5971             ExpectVolume 11996.14#
5972             ExpectBound 0, -1, 0.0#
5973             ExpectBound 1, -1, 0.0#
5974             ExpectBound 2, -1, 0.0#
5975             ExpectBound 0, 1, 100.0#
5976             ExpectBound 1, 1, 60.0#
5977             ExpectBound 2, 1, 2.0#
5978             ExpectSheet "bend_radius", 1.0#
5979             ExpectSheet "k_factor", 0.44#
5980             ExpectSheet "thickness", 2.0#
        Case 69
5982             ExpectVolume 11989.27#
5983             ExpectBound 0, -1, 0.0#
5984             ExpectBound 1, -1, 0.0#
5985             ExpectBound 2, -1, 0.0#
5986             ExpectBound 0, 1, 100.0#
5987             ExpectBound 1, 1, 60.0#
5988             ExpectBound 2, 1, 2.0#
5989             ExpectSheet "bend_radius", 1.0#
5990             ExpectSheet "k_factor", 0.44#
5991             ExpectSheet "thickness", 2.0#
        Case 70
5993             ExpectVolume 11984.55#
5994             ExpectBound 0, -1, 0.0#
5995             ExpectBound 1, -1, 0.0#
5996             ExpectBound 2, -1, 0.0#
5997             ExpectBound 0, 1, 100.0#
5998             ExpectBound 1, 1, 60.0#
5999             ExpectBound 2, 1, 2.0#
6000             ExpectSheet "bend_radius", 1.0#
6001             ExpectSheet "k_factor", 0.44#
6002             ExpectSheet "thickness", 2.0#
        Case 71
6004             ExpectVolume 11943.45#
6005             ExpectBound 0, -1, 0.0#
6006             ExpectBound 1, -1, 0.0#
6007             ExpectBound 2, -1, 0.0#
6008             ExpectBound 0, 1, 100.0#
6009             ExpectBound 1, 1, 60.0#
6010             ExpectBound 2, 1, 2.0#
6011             ExpectSheet "bend_radius", 1.0#
6012             ExpectSheet "k_factor", 0.44#
6013             ExpectSheet "thickness", 2.0#
        Case 72
6015             ExpectVolume 11830.35#
6016             ExpectBound 0, -1, 0.0#
6017             ExpectBound 1, -1, 0.0#
6018             ExpectBound 2, -1, 0.0#
6019             ExpectBound 0, 1, 100.0#
6020             ExpectBound 1, 1, 60.0#
6021             ExpectBound 2, 1, 2.0#
6022             ExpectSheet "bend_radius", 1.0#
6023             ExpectSheet "k_factor", 0.44#
6024             ExpectSheet "thickness", 2.0#
        Case 73
6026             ExpectVolume 11660.71#
6027             ExpectBound 0, -1, 0.0#
6028             ExpectBound 1, -1, 0.0#
6029             ExpectBound 2, -1, 0.0#
6030             ExpectBound 0, 1, 100.0#
6031             ExpectBound 1, 1, 60.0#
6032             ExpectBound 2, 1, 2.0#
6033             ExpectSheet "bend_radius", 1.0#
6034             ExpectSheet "k_factor", 0.44#
6035             ExpectSheet "thickness", 2.0#
        Case 74
6037             ExpectVolume 11660.71#
6038             ExpectBound 0, -1, 0.0#
6039             ExpectBound 1, -1, 0.0#
6040             ExpectBound 2, -1, 0.0#
6041             ExpectBound 0, 1, 100.0#
6042             ExpectBound 1, 1, 60.0#
6043             ExpectBound 2, 1, 2.0#
6044             ExpectSheet "bend_radius", 1.0#
6045             ExpectSheet "k_factor", 0.44#
6046             ExpectSheet "thickness", 2.0#
        Case 142
6048             ExpectVolume 791.888#
6049             ExpectBound 0, -1, -11.0#
6050             ExpectBound 1, -1, -0.997#
6051             ExpectBound 2, -1, -11.0#
6052             ExpectBound 0, 1, 11.0#
6053             ExpectBound 1, 1, 20.997#
6054             ExpectBound 2, 1, 11.0#
        Case 143
6056             ExpectVolume 791.888#
6057             ExpectBound 0, -1, -11.0#
6058             ExpectBound 1, -1, -20.997#
6059             ExpectBound 2, -1, -11.0#
6060             ExpectBound 0, 1, 11.0#
6061             ExpectBound 1, 1, 0.997#
6062             ExpectBound 2, 1, 11.0#
        Case 144
6064             ExpectVolume 791.888#
6065             ExpectBound 0, -1, -11.0#
6066             ExpectBound 1, -1, -0.997#
6067             ExpectBound 2, -1, -11.0#
6068             ExpectBound 0, 1, 11.0#
6069             ExpectBound 1, 1, 20.997#
6070             ExpectBound 2, 1, 11.0#
        Case 145
6072             ExpectVolume 791.888#
6073             ExpectBound 0, -1, -11.0#
6074             ExpectBound 1, -1, -0.997#
6075             ExpectBound 2, -1, -11.0#
6076             ExpectBound 0, 1, 11.0#
6077             ExpectBound 1, 1, 20.997#
6078             ExpectBound 2, 1, 11.0#
        Case 146
6080             ExpectVolume 791.888#
6081             ExpectBound 0, -1, -11.0#
6082             ExpectBound 1, -1, -0.997#
6083             ExpectBound 2, -1, -11.0#
6084             ExpectBound 0, 1, 11.0#
6085             ExpectBound 1, 1, 20.997#
6086             ExpectBound 2, 1, 11.0#
        Case 147
6088             ExpectVolume 1580.51#
6089             ExpectBound 1, -1, -1.0#
6090             ExpectBound 1, 1, 1.0#
6091             ExpectSize 0, 57.023#
6092             ExpectSize 1, 2.0#
6093             ExpectSize 2, 59.512#
        Case 148
6095             ExpectBound 1, -1, -0.997#
6096             ExpectBound 1, 1, 20.998#
6097             ExpectSize 0, 28.173#
6098             ExpectSize 1, 21.995#
6099             ExpectSize 2, 28.612#
        Case 149
6101             ExpectBound 0, -1, -11.0#
6102             ExpectBound 1, -1, -0.997#
6103             ExpectBound 2, -1, -11.0#
6104             ExpectBound 0, 1, 11.0#
6105             ExpectBound 2, 1, 11.0#
        Case 150
6107             ExpectVolume 9608.63#
6108             ExpectBound 0, -1, 0.0#
6109             ExpectBound 1, -1, 0.0#
6110             ExpectBound 2, -1, 0.0#
6111             ExpectBound 0, 1, 40.0#
6112             ExpectBound 1, 1, 30.0#
6113             ExpectBound 2, 1, 30.0#
    End Select
6115     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
6119     Select Case index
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
        Case 142: CandidateCount = 9
        Case 143: CandidateCount = 9
        Case 144: CandidateCount = 9
        Case 145: CandidateCount = 9
        Case 146: CandidateCount = 9
        Case 147: CandidateCount = 9
        Case 148: CandidateCount = 9
        Case 149: CandidateCount = 3
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
6146     Select Case index
        Case 9
6148             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6149             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6150             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6151             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
6153             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6154             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6155             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6156             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 50
6158             If number = 1 Then CandidateName = "length-less-thickness"
6159             If number = 2 Then CandidateName = "profile-less-thickness"
6160             If number = 3 Then CandidateName = "offset-less-thickness"
6161             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
6163             If number = 1 Then CandidateName = "length-less-thickness"
6164             If number = 2 Then CandidateName = "profile-less-thickness"
6165             If number = 3 Then CandidateName = "offset-less-thickness"
6166             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
6168             If number = 1 Then CandidateName = "length-less-thickness"
6169             If number = 2 Then CandidateName = "profile-less-thickness"
6170             If number = 3 Then CandidateName = "offset-less-thickness"
6171             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
6173             If number = 1 Then CandidateName = "length-less-thickness"
6174             If number = 2 Then CandidateName = "profile-less-thickness"
6175             If number = 3 Then CandidateName = "offset-less-thickness"
6176             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
6178             If number = 1 Then CandidateName = "length-less-thickness"
6179             If number = 2 Then CandidateName = "profile-less-thickness"
6180             If number = 3 Then CandidateName = "offset-less-thickness"
6181             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
6183             If number = 1 Then CandidateName = "length-less-thickness"
6184             If number = 2 Then CandidateName = "profile-less-thickness"
6185             If number = 3 Then CandidateName = "offset-less-thickness"
6186             If number = 4 Then CandidateName = "unchanged-length"
        Case 56
6188             If number = 1 Then CandidateName = "reverse-false"
6189             If number = 2 Then CandidateName = "reverse-true"
6190             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6191             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 57
6193             If number = 1 Then CandidateName = "reverse-false"
6194             If number = 2 Then CandidateName = "reverse-true"
6195             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6196             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
6198             If number = 1 Then CandidateName = "reverse-false"
6199             If number = 2 Then CandidateName = "reverse-true"
6200             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6201             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
6203             If number = 1 Then CandidateName = "reverse-false"
6204             If number = 2 Then CandidateName = "reverse-true"
6205             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6206             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 63
6208             If number = 1 Then CandidateName = "length-less-thickness"
6209             If number = 2 Then CandidateName = "profile-less-thickness"
6210             If number = 3 Then CandidateName = "offset-less-thickness"
6211             If number = 4 Then CandidateName = "unchanged-length"
        Case 87
6213             If number = 1 Then CandidateName = "edge-distance-align1"
6214             If number = 2 Then CandidateName = "edge-distance-align2"
6215             If number = 3 Then CandidateName = "face-distance-align1"
6216             If number = 4 Then CandidateName = "face-distance-align2"
6217             If number = 5 Then CandidateName = "face-distance-flip"
        Case 142
6219             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6220             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6221             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6222             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6223             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6224             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6225             If number = 7 Then CandidateName = "edge-start-vertex"
6226             If number = 8 Then CandidateName = "curve-start-vertex"
6227             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 143
6229             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6230             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6231             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6232             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6233             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6234             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6235             If number = 7 Then CandidateName = "edge-start-vertex"
6236             If number = 8 Then CandidateName = "curve-start-vertex"
6237             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 144
6239             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6240             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6241             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6242             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6243             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6244             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6245             If number = 7 Then CandidateName = "edge-start-vertex"
6246             If number = 8 Then CandidateName = "curve-start-vertex"
6247             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 145
6249             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6250             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6251             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6252             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6253             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6254             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6255             If number = 7 Then CandidateName = "edge-start-vertex"
6256             If number = 8 Then CandidateName = "curve-start-vertex"
6257             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 146
6259             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6260             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6261             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6262             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6263             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6264             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6265             If number = 7 Then CandidateName = "edge-start-vertex"
6266             If number = 8 Then CandidateName = "curve-start-vertex"
6267             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 147
6269             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6270             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6271             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6272             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6273             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6274             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6275             If number = 7 Then CandidateName = "edge-start-vertex"
6276             If number = 8 Then CandidateName = "curve-start-vertex"
6277             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 148
6279             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6280             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6281             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6282             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6283             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6284             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6285             If number = 7 Then CandidateName = "edge-start-vertex"
6286             If number = 8 Then CandidateName = "curve-start-vertex"
6287             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 149
6289             If number = 1 Then CandidateName = "segments-only-height-pitch"
6290             If number = 2 Then CandidateName = "first-pitch-before-insert"
6291             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Sub PlacementChecks(ByVal index As Long)
6296     placementProblems = "": placementChecked = 0: placementSkipped = 0
6297     Select Case index
        Case 98
6299             RefreshComponents
6300             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6301             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 99
6303             RefreshComponents
6304             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6305             CheckPlacement "block2", Array(40.0#, 0.0#, 20.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#), True, True
        Case 100
6307             RefreshComponents
6308             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6309             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#), True, True
        Case 101
6311             RefreshComponents
6312             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6313             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6314             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 102
6316             RefreshComponents
6317             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6318             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6319             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 103
6321             RefreshComponents
6322             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6323             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6324             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 104
6326             RefreshComponents
6327             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6328             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6329             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 105
6331             RefreshComponents
6332             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6333             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6334             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6335             CheckPlacement "mid2/ring", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6336             CheckPlacement "mid2/pair/block", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6337             CheckPlacement "mid2/pair/pin", Array(80.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 106
6339             RefreshComponents
6340             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6341             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 107
6343             RefreshComponents
6344             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6345             CheckPlacement "block2", Array(5.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 108
6347             RefreshComponents
6348             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6349             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 109
6351             RefreshComponents
6352             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6353             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 110
6355             RefreshComponents
6356             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6357             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 111
6359             RefreshComponents
6360             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6361             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 112
6363             RefreshComponents
6364             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6365             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 113
6367             RefreshComponents
6368             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6369             CheckPlacement "block2", Array(20.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 114
6371             RefreshComponents
6372             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6373             CheckPlacement "block2", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 115
6375             RefreshComponents
6376             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6377             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 116
6379             RefreshComponents
6380             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6381             CheckPlacement "block", Array(0.0#, 0.0#, 35.0#), Array(0.707107#, -0.707107#, 0.0#, 0.707107#, 0.707107#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 117
6383             RefreshComponents
6384             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6385             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 118
6387             RefreshComponents
6388             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6389             CheckPlacement "block2", Array(15.0#, 5.0#, 10.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 119
6391             RefreshComponents
6392             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6393             CheckPlacement "block2", Array(20.0#, -20.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 120
6395             RefreshComponents
6396             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6397             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 121
6399             RefreshComponents
6400             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6401             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#), True, False
        Case 122
6403             RefreshComponents
6404             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6405             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(0.707107#, 0.0#, 0.707107#, 0.0#, 1.0#, 0.0#, -0.707107#, 0.0#, 0.707107#), True, False
        Case 136
6407             RefreshComponents
6408             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6409             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6410             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 137
6412             RefreshComponents
6413             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6414             placementSkipped = placementSkipped + 1
6415             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 138
6417             RefreshComponents
6418             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6419             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6420             placementSkipped = placementSkipped + 1
        Case 139
6422             RefreshComponents
6423             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
6424             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
6425             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
    End Select
6427     FinishPlacements
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
6431     Select Case index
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
        Case 140: IsAssembly = True
        Case 141: IsAssembly = True
        Case 142: IsAssembly = False
        Case 143: IsAssembly = False
        Case 144: IsAssembly = False
        Case 145: IsAssembly = False
        Case 146: IsAssembly = False
        Case 147: IsAssembly = False
        Case 148: IsAssembly = False
        Case 149: IsAssembly = False
        Case 150: IsAssembly = False
        Case 151: IsAssembly = False
    End Select
End Function

Private Function IsDrawing(ByVal index As Long) As Boolean
6588     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
6592     Select Case index
        Case 151: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
6598     Select Case index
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
6675             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6676             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
6678             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6679             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
6681             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6682             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
6684             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6685             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
6687             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6688             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
6690             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6691             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
6693             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6694             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6696             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6697             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6699             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6700             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6702             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6703             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6705             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6706             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 86
6708             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6709             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6711             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6712             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6714             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6715             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6717             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6718             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 90
6720             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6721             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6723             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6724             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6726             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6727             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6729             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6730             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6732             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6733             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6735             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6736             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6738             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6739             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
6741             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6742             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 98
6744             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6745             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 99
6747             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6748             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 100
6750             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6751             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 101
6753             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6754             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6755             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 102
6757             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6758             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6759             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 103
6761             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6762             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6763             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 104
6765             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6766             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6767             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 105
6769             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6770             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6771             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 106
6773             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6774             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 107
6776             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6777             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 108
6779             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6780             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 109
6782             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6783             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 110
6785             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6786             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 111
6788             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6789             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 112
6791             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6792             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 113
6794             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6795             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 114
6797             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6798             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 115
6800             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6801             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 116
6803             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
6804             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 117
6806             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6807             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 118
6809             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6810             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 119
6812             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6813             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 120
6815             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6816             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 121
6818             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6819             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 122
6821             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6822             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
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
        Case 135
        Case 136
6837             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6838             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6839             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 137
6841             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6842             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6843             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 138
6845             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6846             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6847             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 139
6849             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6850             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
6851             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
        Case 150
        Case 151
6864             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6869     Select Case index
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
        Case 136: DependencyIds = "P01a,P16a,P02a"
        Case 137: DependencyIds = "P01a,P16a,P02a"
        Case 138: DependencyIds = "P01a,P16a,P02a"
        Case 139: DependencyIds = "P01a,P16a,P02a"
        Case 151: DependencyIds = "D04a"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6931     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6934     doc.ClearSelection2 True
6935     StartSketch "XY", Nothing, 0.0#
6936     p = LocalPoint(0.0#, 0.0#, 0.0#)
6937     q = p
6938     p(0) = p(0) - 0.01#
6939     p(1) = p(1) - 0.015#
6940     q(0) = q(0) + 0.01#
6941     q(1) = q(1) + 0.015#
6942     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6943     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6945     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6946     EndEntity
6947     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6948     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6949     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6951     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6953     doc.SketchManager.InsertSketch True
6954     Set feature = NewestFeature()
6955     Remember "0", feature
6956     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6959     doc.ClearSelection2 True
6960     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6962     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6964     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6965     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6973     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6976     doc.ClearSelection2 True
6977     StartSketch "XY", Nothing, 0.0#
6978     p = LocalPoint(0.0#, 0.0#, 0.0#)
6979     q = p
6980     p(0) = p(0) - 0.01#
6981     p(1) = p(1) - 0.015#
6982     q(0) = q(0) + 0.01#
6983     q(1) = q(1) + 0.015#
6984     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6985     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6987     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6988     EndEntity
6989     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6990     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6991     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6993     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6995     doc.SketchManager.InsertSketch True
6996     Set feature = NewestFeature()
6997     Remember "0", feature
6998     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7001     doc.ClearSelection2 True
7002     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7004     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7006     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7007     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7016     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7019     doc.ClearSelection2 True
7020     StartSketch "XZ", Nothing, 0.0#
7021     p = LocalPoint(0.02#, 0.0#, 0.0#)
7022     q = LocalPoint(0.03#, 0.0#, 0.04#)
7023     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7024     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7026     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7027     EndEntity
7028     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7029     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7030     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7032     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7034     doc.SketchManager.InsertSketch True
7035     Set feature = NewestFeature()
7036     Remember "0", feature
7037     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7040     doc.ClearSelection2 True
7041     Set feature = Ref("last")
7042     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7044     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7046     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7048     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7050     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7051     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7060     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7063     doc.ClearSelection2 True
7064     StartSketch "XZ", Nothing, 0.0#
7065     p = LocalPoint(0.02#, 0.0#, 0.0#)
7066     q = LocalPoint(0.03#, 0.0#, 0.04#)
7067     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7068     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7070     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7071     EndEntity
7072     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7073     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7074     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7078     doc.SketchManager.InsertSketch True
7079     Set feature = NewestFeature()
7080     Remember "0", feature
7081     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7084     doc.ClearSelection2 True
7085     Set feature = Ref("last")
7086     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7088     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7090     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7092     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7094     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7095     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7104     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7107     doc.ClearSelection2 True
7108     StartSketch "XY", Nothing, 0.0#
7109     p = LocalPoint(0.0#, 0.0#, 0.0#)
7110     q = p
7111     p(0) = p(0) - 0.01#
7112     p(1) = p(1) - 0.015#
7113     q(0) = q(0) + 0.01#
7114     q(1) = q(1) + 0.015#
7115     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7116     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7118     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7119     EndEntity
7120     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7121     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7122     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7124     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7126     doc.SketchManager.InsertSketch True
7127     Set feature = NewestFeature()
7128     Remember "0", feature
7129     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7132     doc.ClearSelection2 True
7133     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7135     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7137     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7138     Remember "1", feature
7139     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7142     doc.ClearSelection2 True
7143     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
7144     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7146     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7147     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
7191     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7194     doc.ClearSelection2 True
7195     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
7196     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7198     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
7199     Remember "2", feature
End Sub

Private Sub Build6()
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
7242     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
7243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7245     doc.ClearSelection2 True
7246     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7248     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7249     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7250     Remember "2", feature
End Sub

Private Sub Build7()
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
7293     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
7294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
7297     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7299     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7300     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7301     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7309     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
7313     StartSketch "XY", Nothing, 0.0#
7314     p = LocalPoint(0.0#, 0.0#, 0.0#)
7315     q = p
7316     p(0) = p(0) - 0.01#
7317     p(1) = p(1) - 0.015#
7318     q(0) = q(0) + 0.01#
7319     q(1) = q(1) + 0.015#
7320     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7321     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7323     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7324     EndEntity
7325     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7326     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7327     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7331     doc.SketchManager.InsertSketch True
7332     Set feature = NewestFeature()
7333     Remember "0", feature
7334     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7337     doc.ClearSelection2 True
7338     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7340     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7342     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7343     Remember "1", feature
7344     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
7345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
7348     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
7349     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7351     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
7352     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7353     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
7363     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7366     doc.ClearSelection2 True
7367     StartSketch "XY", Nothing, 0.0#
7368     p = LocalPoint(0.0#, 0.0#, 0.0#)
7369     q = p
7370     p(0) = p(0) - 0.01#
7371     p(1) = p(1) - 0.015#
7372     q(0) = q(0) + 0.01#
7373     q(1) = q(1) + 0.015#
7374     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7375     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7377     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7378     EndEntity
7379     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7380     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7381     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7383     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7385     doc.SketchManager.InsertSketch True
7386     Set feature = NewestFeature()
7387     Remember "0", feature
7388     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7391     doc.ClearSelection2 True
7392     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7394     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7396     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7397     Remember "1", feature
7398     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
7399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7401     doc.ClearSelection2 True
7402     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
7403     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
7404     If Not IsFilletCandidate(probeCandidate) Then
7405         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
7406         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7408         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
7409         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
7410         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
7412         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
7414     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
7415     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
7425     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7428     doc.ClearSelection2 True
7429     StartSketch "XY", Nothing, 0.0#
7430     p = LocalPoint(0.0#, 0.0#, 0.0#)
7431     q = p
7432     p(0) = p(0) - 0.01#
7433     p(1) = p(1) - 0.015#
7434     q(0) = q(0) + 0.01#
7435     q(1) = q(1) + 0.015#
7436     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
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
7450     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7453     doc.ClearSelection2 True
7454     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7456     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7458     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7459     Remember "1", feature
7460     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
7461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7463     doc.ClearSelection2 True
7464     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
7465     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
7466     If Not IsFilletCandidate(probeCandidate) Then
7467         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
7468         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
7470         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
7471         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
7472         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
7474         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
7476     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
7477     Remember "2", feature
End Sub

Private Sub Build11()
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
7520     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
7521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7523     doc.ClearSelection2 True
7524     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7526     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
7527     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7528     Remember "2", feature
End Sub

Private Sub Build12()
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
7571     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
7572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7574     doc.ClearSelection2 True
7575     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7577     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
7578     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7579     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7587     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7590     doc.ClearSelection2 True
7591     StartSketch "XY", Nothing, 0.0#
7592     p = LocalPoint(0.0#, 0.0#, 0.0#)
7593     q = p
7594     p(0) = p(0) - 0.01#
7595     p(1) = p(1) - 0.015#
7596     q(0) = q(0) + 0.01#
7597     q(1) = q(1) + 0.015#
7598     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7599     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7601     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7602     EndEntity
7603     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7604     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7605     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7609     doc.SketchManager.InsertSketch True
7610     Set feature = NewestFeature()
7611     Remember "0", feature
7612     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7615     doc.ClearSelection2 True
7616     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7618     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7620     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7621     Remember "1", feature
7622     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
7623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7625     doc.ClearSelection2 True
7626     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
7627     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7629     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
7630     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7631     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7639     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7642     doc.ClearSelection2 True
7643     StartSketch "XY", Nothing, 0.0#
7644     p = LocalPoint(0.0#, 0.0#, 0.0#)
7645     q = p
7646     p(0) = p(0) - 0.01#
7647     p(1) = p(1) - 0.015#
7648     q(0) = q(0) + 0.01#
7649     q(1) = q(1) + 0.015#
7650     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7651     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7653     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7654     EndEntity
7655     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7656     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7657     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7661     doc.SketchManager.InsertSketch True
7662     Set feature = NewestFeature()
7663     Remember "0", feature
7664     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7667     doc.ClearSelection2 True
7668     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7670     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7672     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7673     Remember "1", feature
7674     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
7675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7677     doc.ClearSelection2 True
7678     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
7679     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
7681     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
7682     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7683     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7691     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7694     doc.ClearSelection2 True
7695     StartSketch "XY", Nothing, 0.0#
7696     p = LocalPoint(0.0#, 0.0#, 0.0#)
7697     q = p
7698     p(0) = p(0) - 0.01#
7699     p(1) = p(1) - 0.015#
7700     q(0) = q(0) + 0.01#
7701     q(1) = q(1) + 0.015#
7702     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7703     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7705     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7706     EndEntity
7707     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7708     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7709     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7713     doc.SketchManager.InsertSketch True
7714     Set feature = NewestFeature()
7715     Remember "0", feature
7716     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7719     doc.ClearSelection2 True
7720     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7722     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7724     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7725     Remember "1", feature
7726     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7729     doc.ClearSelection2 True
7730     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
7731     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7732     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7740     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7743     doc.ClearSelection2 True
7744     StartSketch "XY", Nothing, 0.0#
7745     p = LocalPoint(0.0#, 0.0#, 0.0#)
7746     q = p
7747     p(0) = p(0) - 0.01#
7748     p(1) = p(1) - 0.015#
7749     q(0) = q(0) + 0.01#
7750     q(1) = q(1) + 0.015#
7751     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7752     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7754     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7755     EndEntity
7756     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7757     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7758     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7760     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7762     doc.SketchManager.InsertSketch True
7763     Set feature = NewestFeature()
7764     Remember "0", feature
7765     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7768     doc.ClearSelection2 True
7769     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7771     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7773     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7774     Remember "1", feature
7775     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7778     doc.ClearSelection2 True
7779     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
7780     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7781     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7789     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7792     doc.ClearSelection2 True
7793     StartSketch "XY", Nothing, 0.0#
7794     p = LocalPoint(0.0#, 0.0#, 0.0#)
7795     q = p
7796     p(0) = p(0) - 0.01#
7797     p(1) = p(1) - 0.015#
7798     q(0) = q(0) + 0.01#
7799     q(1) = q(1) + 0.015#
7800     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7801     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7803     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7804     EndEntity
7805     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7806     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7807     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7809     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7811     doc.SketchManager.InsertSketch True
7812     Set feature = NewestFeature()
7813     Remember "0", feature
7814     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7817     doc.ClearSelection2 True
7818     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7820     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7822     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7823     Remember "1", feature
7824     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
7825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7827     doc.ClearSelection2 True
7828     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7830     doc.InsertFeatureShell 0.0015#, False
7831     Set feature = NewestFeature()
7832     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7834     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7835     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7843     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7846     doc.ClearSelection2 True
7847     StartSketch "XY", Nothing, 0.0#
7848     p = LocalPoint(0.0#, 0.0#, 0.0#)
7849     q = p
7850     p(0) = p(0) - 0.01#
7851     p(1) = p(1) - 0.015#
7852     q(0) = q(0) + 0.01#
7853     q(1) = q(1) + 0.015#
7854     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7855     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7857     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7858     EndEntity
7859     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7860     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7861     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7865     doc.SketchManager.InsertSketch True
7866     Set feature = NewestFeature()
7867     Remember "0", feature
7868     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7874     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7876     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7877     Remember "1", feature
7878     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7881     doc.ClearSelection2 True
7882     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7884     doc.InsertFeatureShell 0.002#, False
7885     Set feature = NewestFeature()
7886     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7888     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7889     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7900     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7903     doc.ClearSelection2 True
7904     StartSketch "XY", Nothing, 0.0#
7905     p = LocalPoint(0.0#, 0.0#, 0.0#)
7906     q = LocalPoint(0.06#, 0.04#, 0.0#)
7907     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7908     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7910     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7911     EndEntity
7912     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7913     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7914     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7916     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7918     doc.SketchManager.InsertSketch True
7919     Set feature = NewestFeature()
7920     Remember "0", feature
7921     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7924     doc.ClearSelection2 True
7925     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7927     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7929     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7930     Remember "1", feature
7931     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7934     doc.ClearSelection2 True
7935     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7936     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7938     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7939     Remember "hole", feature
7940     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7943     doc.ClearSelection2 True
7944     Set axis1 = WorldAxis(1, 0, 0)
7945     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7947     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7949     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7951     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7952     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7954     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7956     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7957     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7968     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7971     doc.ClearSelection2 True
7972     StartSketch "XY", Nothing, 0.0#
7973     p = LocalPoint(0.0#, 0.0#, 0.0#)
7974     q = LocalPoint(0.06#, 0.04#, 0.0#)
7975     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7976     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7978     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7979     EndEntity
7980     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7981     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7982     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7984     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7986     doc.SketchManager.InsertSketch True
7987     Set feature = NewestFeature()
7988     Remember "0", feature
7989     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7992     doc.ClearSelection2 True
7993     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7995     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7997     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7998     Remember "1", feature
7999     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8002     doc.ClearSelection2 True
8003     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
8004     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8006     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8007     Remember "hole", feature
8008     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
8009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8011     doc.ClearSelection2 True
8012     Set axis1 = WorldAxis(1, 0, 0)
8013     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8015     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8017     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8019     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8020     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8022     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8024     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
8025     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8034     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8037     doc.ClearSelection2 True
8038     StartSketch "XY", Nothing, 0.0#
8039     p = LocalPoint(0.0#, 0.0#, 0.0#)
8040     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8041     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8043     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8044     EndEntity
8045     Require segment, "Sketch entity creation failed"
8046     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8048     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8050     doc.SketchManager.InsertSketch True
8051     Set feature = NewestFeature()
8052     Remember "0", feature
8053     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8059     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8061     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8062     Remember "1", feature
8063     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8066     doc.ClearSelection2 True
8067     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8068     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8070     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8071     Remember "hole", feature
8072     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8075     doc.ClearSelection2 True
8076     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8078     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8080     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8081     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8083     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8085     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
8086     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8095     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8098     doc.ClearSelection2 True
8099     StartSketch "XY", Nothing, 0.0#
8100     p = LocalPoint(0.0#, 0.0#, 0.0#)
8101     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8102     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8104     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8105     EndEntity
8106     Require segment, "Sketch entity creation failed"
8107     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8109     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8111     doc.SketchManager.InsertSketch True
8112     Set feature = NewestFeature()
8113     Remember "0", feature
8114     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8117     doc.ClearSelection2 True
8118     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8120     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8122     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8123     Remember "1", feature
8124     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8127     doc.ClearSelection2 True
8128     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8129     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8131     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8132     Remember "hole", feature
8133     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8136     doc.ClearSelection2 True
8137     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8139     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8141     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8142     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8144     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8146     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
8147     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8155     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8158     doc.ClearSelection2 True
8159     StartSketch "XY", Nothing, 0.0#
8160     p = LocalPoint(0.0#, 0.0#, 0.0#)
8161     q = p
8162     p(0) = p(0) - 0.01#
8163     p(1) = p(1) - 0.015#
8164     q(0) = q(0) + 0.01#
8165     q(1) = q(1) + 0.015#
8166     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8167     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8169     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8170     EndEntity
8171     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8172     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8173     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8175     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8177     doc.SketchManager.InsertSketch True
8178     Set feature = NewestFeature()
8179     Remember "0", feature
8180     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8183     doc.ClearSelection2 True
8184     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8186     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8188     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8189     Remember "1", feature
8190     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
8191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8193     doc.ClearSelection2 True
8194     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
8195     p = LocalPoint(0.0#, 0.015#, 0.005#)
8196     q = p
8197     p(0) = p(0) - 0.0025#
8198     p(1) = p(1) - 0.0025#
8199     q(0) = q(0) + 0.0025#
8200     q(1) = q(1) + 0.0025#
8201     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8202     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8204     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8205     EndEntity
8206     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8207     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8208     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8210     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8212     doc.SketchManager.InsertSketch True
8213     Set feature = NewestFeature()
8214     Remember "boss_profile", feature
8215     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
8216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8218     doc.ClearSelection2 True
8219     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8221     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8223     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
8224     Remember "boss", feature
8225     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
8226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8228     doc.ClearSelection2 True
8229     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
8231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8233     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8234     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8236     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8238     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8239     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8247     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8250     doc.ClearSelection2 True
8251     StartSketch "XY", Nothing, 0.0#
8252     p = LocalPoint(0.0#, 0.0#, 0.0#)
8253     q = p
8254     p(0) = p(0) - 0.01#
8255     p(1) = p(1) - 0.015#
8256     q(0) = q(0) + 0.01#
8257     q(1) = q(1) + 0.015#
8258     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8259     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8261     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8262     EndEntity
8263     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8264     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8265     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8267     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8269     doc.SketchManager.InsertSketch True
8270     Set feature = NewestFeature()
8271     Remember "0", feature
8272     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8275     doc.ClearSelection2 True
8276     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8278     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8280     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8281     Remember "1", feature
8282     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
8283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8285     doc.ClearSelection2 True
8286     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
8287     p = LocalPoint(0.0#, 0.015#, 0.005#)
8288     q = p
8289     p(0) = p(0) - 0.003#
8290     p(1) = p(1) - 0.0025#
8291     q(0) = q(0) + 0.003#
8292     q(1) = q(1) + 0.0025#
8293     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8294     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8296     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8297     EndEntity
8298     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8299     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8300     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8302     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8304     doc.SketchManager.InsertSketch True
8305     Set feature = NewestFeature()
8306     Remember "boss_profile", feature
8307     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
8308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8310     doc.ClearSelection2 True
8311     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8313     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8315     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
8316     Remember "boss", feature
8317     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
8318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8320     doc.ClearSelection2 True
8321     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
8323     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8325     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8326     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8328     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8330     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8331     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
8340     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
8341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8343     doc.ClearSelection2 True
8344     StartSketch "XY", Nothing, 0.0#
8345     p = LocalPoint(0.0#, 0.0#, 0.0#)
8346     q = LocalPoint(0.03#, 0.0#, 0.0#)
8347     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8348     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8350     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8351     EndEntity
8352     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8354     segment.ConstructionGeometry = False
8355     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8356     p = LocalPoint(0.03#, 0.0#, 0.0#)
8357     q = LocalPoint(0.04#, 0.01#, 0.0#)
8358     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
8359     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
8360     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
8362     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
8363     EndEntity
8364     Require segment, "Sketch entity creation failed"
8365     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
8366     p = LocalPoint(0.04#, 0.01#, 0.0#)
8367     q = LocalPoint(0.04#, 0.03#, 0.0#)
8368     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8369     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8371     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8372     EndEntity
8373     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8375     segment.ConstructionGeometry = False
8376     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8378     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8380     doc.SketchManager.InsertSketch True
8381     Set feature = NewestFeature()
8382     Remember "path", feature
8383     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8386     doc.ClearSelection2 True
8387     StartSketch "YZ", Nothing, 0.0#
8388     p = LocalPoint(0.0#, 0.0#, 0.0#)
8389     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.002#))
8390     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8392     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
8393     EndEntity
8394     Require segment, "Sketch entity creation failed"
8395     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8397     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8399     doc.SketchManager.InsertSketch True
8400     Set feature = NewestFeature()
8401     Remember "profile", feature
8402     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8405     doc.ClearSelection2 True
8406     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8408     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8409     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8411     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8413     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8414     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
8423     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
8424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8426     doc.ClearSelection2 True
8427     StartSketch "XY", Nothing, 0.0#
8428     p = LocalPoint(0.0#, 0.0#, 0.0#)
8429     q = LocalPoint(0.03#, 0.0#, 0.0#)
8430     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8431     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8433     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8434     EndEntity
8435     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8437     segment.ConstructionGeometry = False
8438     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8439     p = LocalPoint(0.03#, 0.0#, 0.0#)
8440     q = LocalPoint(0.04#, 0.01#, 0.0#)
8441     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
8442     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
8443     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
8445     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
8446     EndEntity
8447     Require segment, "Sketch entity creation failed"
8448     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
8449     p = LocalPoint(0.04#, 0.01#, 0.0#)
8450     q = LocalPoint(0.04#, 0.03#, 0.0#)
8451     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8452     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8454     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8455     EndEntity
8456     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8458     segment.ConstructionGeometry = False
8459     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8461     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8463     doc.SketchManager.InsertSketch True
8464     Set feature = NewestFeature()
8465     Remember "path", feature
8466     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8469     doc.ClearSelection2 True
8470     StartSketch "YZ", Nothing, 0.0#
8471     p = LocalPoint(0.0#, 0.0#, 0.0#)
8472     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
8473     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8475     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8476     EndEntity
8477     Require segment, "Sketch entity creation failed"
8478     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8480     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8482     doc.SketchManager.InsertSketch True
8483     Set feature = NewestFeature()
8484     Remember "profile", feature
8485     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8488     doc.ClearSelection2 True
8489     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8491     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8492     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8494     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8496     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8497     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8506     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
8507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8509     doc.ClearSelection2 True
8510     StartSketch "XY", Nothing, 0.0#
8511     p = LocalPoint(0.0#, 0.0#, 0.0#)
8512     q = p
8513     p(0) = p(0) - 0.01#
8514     p(1) = p(1) - 0.01#
8515     q(0) = q(0) + 0.01#
8516     q(1) = q(1) + 0.01#
8517     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8518     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8520     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8521     EndEntity
8522     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8523     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8524     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8528     doc.SketchManager.InsertSketch True
8529     Set feature = NewestFeature()
8530     Remember "bottom", feature
8531     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
8532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8534     doc.ClearSelection2 True
8535     StartSketch "XY", Nothing, 0.03#
8536     p = LocalPoint(0.0#, 0.0#, 0.03#)
8537     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8538     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8540     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8541     EndEntity
8542     Require segment, "Sketch entity creation failed"
8543     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8545     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8547     doc.SketchManager.InsertSketch True
8548     Set feature = NewestFeature()
8549     Remember "top", feature
8550     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
8551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8553     doc.ClearSelection2 True
8554     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8556     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
8557     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8559     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
8561     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
8562     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8571     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
8572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8574     doc.ClearSelection2 True
8575     StartSketch "XY", Nothing, 0.0#
8576     p = LocalPoint(0.0#, 0.0#, 0.0#)
8577     q = p
8578     p(0) = p(0) - 0.01#
8579     p(1) = p(1) - 0.01#
8580     q(0) = q(0) + 0.01#
8581     q(1) = q(1) + 0.01#
8582     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8583     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8585     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8586     EndEntity
8587     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8588     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8589     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8593     doc.SketchManager.InsertSketch True
8594     Set feature = NewestFeature()
8595     Remember "bottom", feature
8596     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
8597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8599     doc.ClearSelection2 True
8600     StartSketch "XY", Nothing, 0.04#
8601     p = LocalPoint(0.0#, 0.0#, 0.04#)
8602     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8603     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8605     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8606     EndEntity
8607     Require segment, "Sketch entity creation failed"
8608     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8610     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8612     doc.SketchManager.InsertSketch True
8613     Set feature = NewestFeature()
8614     Remember "top", feature
8615     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
8616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8618     doc.ClearSelection2 True
8619     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8621     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
8622     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8624     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
8626     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
8627     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
8636     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
8637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8639     doc.ClearSelection2 True
8640     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
8642     Set feature = doc.FirstFeature()
8643     Remember "0", feature
8644     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
8645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8647     doc.ClearSelection2 True
8648     StartSketch "XY", Nothing, 0.0#
8649     p = LocalPoint(0.0#, 0.0#, 0.0#)
8650     q = p
8651     p(0) = p(0) - 0.01#
8652     p(1) = p(1) - 0.015#
8653     q(0) = q(0) + 0.01#
8654     q(1) = q(1) + 0.015#
8655     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8656     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8658     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8659     EndEntity
8660     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8661     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8662     Set widthDimension = lastDimension
8663     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8665     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8667     doc.SketchManager.InsertSketch True
8668     Set feature = NewestFeature()
8669     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
8670     Set widthDimension = Nothing
8671     Remember "1", feature
8672     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8675     doc.ClearSelection2 True
8676     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8678     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8680     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8681     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
8683     Set display = feature.GetFirstDisplayDimension()
8684     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
8686     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
8687     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
8696     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
8697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8699     doc.ClearSelection2 True
8700     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
8702     Set feature = doc.FirstFeature()
8703     Remember "0", feature
8704     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
8705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8707     doc.ClearSelection2 True
8708     StartSketch "XY", Nothing, 0.0#
8709     p = LocalPoint(0.0#, 0.0#, 0.0#)
8710     q = p
8711     p(0) = p(0) - 0.0125#
8712     p(1) = p(1) - 0.015#
8713     q(0) = q(0) + 0.0125#
8714     q(1) = q(1) + 0.015#
8715     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8716     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8718     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8719     EndEntity
8720     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8721     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8722     Set widthDimension = lastDimension
8723     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8725     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8727     doc.SketchManager.InsertSketch True
8728     Set feature = NewestFeature()
8729     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
8730     Set widthDimension = Nothing
8731     Remember "1", feature
8732     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8733     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8735     doc.ClearSelection2 True
8736     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8738     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8740     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8741     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
8743     Set display = feature.GetFirstDisplayDimension()
8744     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
8746     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
8747     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8754     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
8755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8757     doc.ClearSelection2 True
8758     StartSketch "XY", Nothing, 0.015#
8759     p = LocalPoint(0.0#, 0.0#, 0.015#)
8760     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8761     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8763     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8764     EndEntity
8765     Require segment, "Sketch entity creation failed"
8766     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8768     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8770     doc.SketchManager.InsertSketch True
8771     Set feature = NewestFeature()
8772     Remember "0", feature
8773     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8776     doc.ClearSelection2 True
8777     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8779     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8781     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8782     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8789     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
8790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8792     doc.ClearSelection2 True
8793     StartSketch "XY", Nothing, 0.02#
8794     p = LocalPoint(0.0#, 0.0#, 0.02#)
8795     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8796     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8798     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8799     EndEntity
8800     Require segment, "Sketch entity creation failed"
8801     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8805     doc.SketchManager.InsertSketch True
8806     Set feature = NewestFeature()
8807     Remember "0", feature
8808     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8811     doc.ClearSelection2 True
8812     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8814     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8816     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8817     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8825     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8828     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8830     doc.SketchManager.Insert3DSketch True
8831     p = Array(0.0#, 0.0#, 0.0#)
8832     q = Array(0.02#, 0.0#, 0.0#)
8833     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8834     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8836     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8837     EndEntity
8838     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8840     segment.ConstructionGeometry = False
8841     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8842     p = Array(0.02#, 0.0#, 0.0#)
8843     q = Array(0.02#, 0.02#, 0.01#)
8844     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8845     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8847     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8848     EndEntity
8849     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8851     segment.ConstructionGeometry = False
8852     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8854     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8856     doc.SketchManager.Insert3DSketch True
8857     Set feature = NewestFeature()
8858     Remember "path", feature
8859     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8862     doc.ClearSelection2 True
8863     StartSketch "YZ", Nothing, 0.0#
8864     p = LocalPoint(0.0#, 0.0#, 0.0#)
8865     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8866     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8868     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8869     EndEntity
8870     Require segment, "Sketch entity creation failed"
8871     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8873     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8875     doc.SketchManager.InsertSketch True
8876     Set feature = NewestFeature()
8877     Remember "profile", feature
8878     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8881     doc.ClearSelection2 True
8882     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8884     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8885     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8887     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8889     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8890     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8898     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8903     doc.SketchManager.Insert3DSketch True
8904     p = Array(0.0#, 0.0#, 0.0#)
8905     q = Array(0.02#, 0.0#, 0.0#)
8906     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8907     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8909     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8910     EndEntity
8911     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8913     segment.ConstructionGeometry = False
8914     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8915     p = Array(0.02#, 0.0#, 0.0#)
8916     q = Array(0.02#, 0.02#, 0.015#)
8917     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8918     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8920     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8921     EndEntity
8922     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8924     segment.ConstructionGeometry = False
8925     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8927     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8929     doc.SketchManager.Insert3DSketch True
8930     Set feature = NewestFeature()
8931     Remember "path", feature
8932     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8935     doc.ClearSelection2 True
8936     StartSketch "YZ", Nothing, 0.0#
8937     p = LocalPoint(0.0#, 0.0#, 0.0#)
8938     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8939     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8941     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8942     EndEntity
8943     Require segment, "Sketch entity creation failed"
8944     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8946     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8948     doc.SketchManager.InsertSketch True
8949     Set feature = NewestFeature()
8950     Remember "profile", feature
8951     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8954     doc.ClearSelection2 True
8955     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8957     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8958     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8960     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8962     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8963     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8972     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8975     doc.ClearSelection2 True
8976     StartSketch "XY", Nothing, 0.0#
8977     p = LocalPoint(0.0#, 0.0#, 0.0#)
8978     q = p
8979     p(0) = p(0) - 0.01#
8980     p(1) = p(1) - 0.015#
8981     q(0) = q(0) + 0.01#
8982     q(1) = q(1) + 0.015#
8983     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8984     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8986     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8987     EndEntity
8988     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8989     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8990     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8994     doc.SketchManager.InsertSketch True
8995     Set feature = NewestFeature()
8996     Remember "0", feature
8997     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9000     doc.ClearSelection2 True
9001     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9003     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9005     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9006     Remember "1", feature
9007     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
9008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9010     doc.ClearSelection2 True
9011     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9013     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9015     doc.GraphicsRedraw2
9016     Set feature = lastFeature
9017     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9026     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9029     doc.ClearSelection2 True
9030     StartSketch "XY", Nothing, 0.0#
9031     p = LocalPoint(0.0#, 0.0#, 0.0#)
9032     q = p
9033     p(0) = p(0) - 0.01#
9034     p(1) = p(1) - 0.015#
9035     q(0) = q(0) + 0.01#
9036     q(1) = q(1) + 0.015#
9037     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9038     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9040     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9041     EndEntity
9042     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9043     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9044     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9048     doc.SketchManager.InsertSketch True
9049     Set feature = NewestFeature()
9050     Remember "0", feature
9051     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9054     doc.ClearSelection2 True
9055     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9057     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9059     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9060     Remember "1", feature
9061     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
9062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9064     doc.ClearSelection2 True
9065     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9067     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9069     doc.GraphicsRedraw2
9070     Set feature = lastFeature
9071     Remember "2", feature
9072     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
9073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9075     doc.ClearSelection2 True
9076     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9078     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9080     doc.GraphicsRedraw2
9081     Set feature = lastFeature
9082     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9089     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9090     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9092     doc.ClearSelection2 True
9093     StartSketch "XY", Nothing, 0.0#
9094     p = LocalPoint(0.0#, 0.0#, 0.0#)
9095     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
9096     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9098     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
9099     EndEntity
9100     Require segment, "Sketch entity creation failed"
9101     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9103     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9105     doc.SketchManager.InsertSketch True
9106     Set feature = NewestFeature()
9107     Remember "0", feature
9108     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9111     doc.ClearSelection2 True
9112     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9114     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9116     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9117     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9125     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9128     doc.ClearSelection2 True
9129     StartSketch "XY", Nothing, 0.0#
9130     p = LocalPoint(0.0#, 0.0#, 0.0#)
9131     q = LocalPoint(0.1#, 0.06#, 0.0#)
9132     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9133     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9135     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9136     EndEntity
9137     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9138     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9139     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9141     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9143     doc.SketchManager.InsertSketch True
9144     Set feature = NewestFeature()
9145     Remember "0", feature
9146     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9149     doc.ClearSelection2 True
9150     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9151     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9159     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9162     doc.ClearSelection2 True
9163     StartSketch "XY", Nothing, 0.0#
9164     p = LocalPoint(0.0#, 0.0#, 0.0#)
9165     q = LocalPoint(0.1#, 0.06#, 0.0#)
9166     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9167     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9169     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9170     EndEntity
9171     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9172     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9173     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9175     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9177     doc.SketchManager.InsertSketch True
9178     Set feature = NewestFeature()
9179     Remember "0", feature
9180     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9183     doc.ClearSelection2 True
9184     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
9185     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9194     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9197     doc.ClearSelection2 True
9198     StartSketch "XY", Nothing, 0.0#
9199     p = LocalPoint(0.0#, 0.0#, 0.0#)
9200     q = LocalPoint(0.1#, 0.06#, 0.0#)
9201     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9202     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9204     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9205     EndEntity
9206     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9207     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9208     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9210     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9212     doc.SketchManager.InsertSketch True
9213     Set feature = NewestFeature()
9214     Remember "0", feature
9215     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9218     doc.ClearSelection2 True
9219     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9220     Remember "1", feature
9221     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9224     doc.ClearSelection2 True
9225     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9226     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9227     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9236     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9239     doc.ClearSelection2 True
9240     StartSketch "XY", Nothing, 0.0#
9241     p = LocalPoint(0.0#, 0.0#, 0.0#)
9242     q = LocalPoint(0.1#, 0.06#, 0.0#)
9243     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9244     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9246     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9247     EndEntity
9248     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9249     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9250     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9252     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9254     doc.SketchManager.InsertSketch True
9255     Set feature = NewestFeature()
9256     Remember "0", feature
9257     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9260     doc.ClearSelection2 True
9261     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9262     Remember "1", feature
9263     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9266     doc.ClearSelection2 True
9267     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9268     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9269     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9278     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9281     doc.ClearSelection2 True
9282     StartSketch "XY", Nothing, 0.0#
9283     p = LocalPoint(0.0#, 0.0#, 0.0#)
9284     q = LocalPoint(0.1#, 0.06#, 0.0#)
9285     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9286     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9288     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9289     EndEntity
9290     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9291     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9292     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9294     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9296     doc.SketchManager.InsertSketch True
9297     Set feature = NewestFeature()
9298     Remember "0", feature
9299     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9302     doc.ClearSelection2 True
9303     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9304     Remember "1", feature
9305     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9308     doc.ClearSelection2 True
9309     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9310     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9311     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9320     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9321     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9323     doc.ClearSelection2 True
9324     StartSketch "XY", Nothing, 0.0#
9325     p = LocalPoint(0.0#, 0.0#, 0.0#)
9326     q = LocalPoint(0.1#, 0.06#, 0.0#)
9327     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9328     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9330     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9331     EndEntity
9332     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9333     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9334     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9336     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9338     doc.SketchManager.InsertSketch True
9339     Set feature = NewestFeature()
9340     Remember "0", feature
9341     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9344     doc.ClearSelection2 True
9345     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9346     Remember "1", feature
9347     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9350     doc.ClearSelection2 True
9351     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9352     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9353     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9362     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9365     doc.ClearSelection2 True
9366     StartSketch "XY", Nothing, 0.0#
9367     p = LocalPoint(0.0#, 0.0#, 0.0#)
9368     q = LocalPoint(0.1#, 0.06#, 0.0#)
9369     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9370     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9372     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9373     EndEntity
9374     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9375     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9376     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9378     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9380     doc.SketchManager.InsertSketch True
9381     Set feature = NewestFeature()
9382     Remember "0", feature
9383     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9386     doc.ClearSelection2 True
9387     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9388     Remember "1", feature
9389     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9392     doc.ClearSelection2 True
9393     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9394     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9395     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
9405     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9408     doc.ClearSelection2 True
9409     StartSketch "XY", Nothing, 0.0#
9410     p = LocalPoint(0.0#, 0.0#, 0.0#)
9411     q = LocalPoint(0.1#, 0.06#, 0.0#)
9412     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9413     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9415     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9416     EndEntity
9417     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9418     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9419     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9421     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9423     doc.SketchManager.InsertSketch True
9424     Set feature = NewestFeature()
9425     Remember "0", feature
9426     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9429     doc.ClearSelection2 True
9430     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9431     Remember "1", feature
9432     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9435     doc.ClearSelection2 True
9436     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9437     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
9438     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9439     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
9449     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9452     doc.ClearSelection2 True
9453     StartSketch "XY", Nothing, 0.0#
9454     p = LocalPoint(0.0#, 0.0#, 0.0#)
9455     q = LocalPoint(0.1#, 0.06#, 0.0#)
9456     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9457     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9459     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9460     EndEntity
9461     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9462     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9463     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9465     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9467     doc.SketchManager.InsertSketch True
9468     Set feature = NewestFeature()
9469     Remember "0", feature
9470     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9473     doc.ClearSelection2 True
9474     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9475     Remember "1", feature
9476     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9479     doc.ClearSelection2 True
9480     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9481     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
9482     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9483     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9492     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9495     doc.ClearSelection2 True
9496     StartSketch "XY", Nothing, 0.0#
9497     p = LocalPoint(0.0#, 0.0#, 0.0#)
9498     q = LocalPoint(0.1#, 0.06#, 0.0#)
9499     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9500     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9502     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9503     EndEntity
9504     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9505     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9506     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9510     doc.SketchManager.InsertSketch True
9511     Set feature = NewestFeature()
9512     Remember "0", feature
9513     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9516     doc.ClearSelection2 True
9517     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9518     Remember "1", feature
9519     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9522     doc.ClearSelection2 True
9523     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9524     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#, 0)
9525     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9538     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9541     doc.ClearSelection2 True
9542     StartSketch "XY", Nothing, 0.0#
9543     p = LocalPoint(0.0#, 0.0#, 0.0#)
9544     q = LocalPoint(0.1#, 0.06#, 0.0#)
9545     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9546     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9548     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9549     EndEntity
9550     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9551     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9552     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9556     doc.SketchManager.InsertSketch True
9557     Set feature = NewestFeature()
9558     Remember "0", feature
9559     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9562     doc.ClearSelection2 True
9563     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9564     Remember "1", feature
9565     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 2, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""k_factor"": 0.3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9568     doc.ClearSelection2 True
9569     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9570     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)
9571     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9580     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9583     doc.ClearSelection2 True
9584     StartSketch "XY", Nothing, 0.0#
9585     p = LocalPoint(0.0#, 0.0#, 0.0#)
9586     q = LocalPoint(0.1#, 0.06#, 0.0#)
9587     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9588     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9590     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9591     EndEntity
9592     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9593     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9594     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9596     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9598     doc.SketchManager.InsertSketch True
9599     Set feature = NewestFeature()
9600     Remember "0", feature
9601     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9604     doc.ClearSelection2 True
9605     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9606     Remember "1", feature
9607     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9610     doc.ClearSelection2 True
9611     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9612     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9613     Set flangeEdges(0) = segment
9614     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9615     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9616     Set flangeEdges(1) = segment
9617     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9618     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9619     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9620     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9629     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9632     doc.ClearSelection2 True
9633     StartSketch "XY", Nothing, 0.0#
9634     p = LocalPoint(0.0#, 0.0#, 0.0#)
9635     q = LocalPoint(0.1#, 0.06#, 0.0#)
9636     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9637     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9639     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9640     EndEntity
9641     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9642     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9643     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9645     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9647     doc.SketchManager.InsertSketch True
9648     Set feature = NewestFeature()
9649     Remember "0", feature
9650     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9653     doc.ClearSelection2 True
9654     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9655     Remember "1", feature
9656     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9659     doc.ClearSelection2 True
9660     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9661     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9662     Set flangeEdges(0) = segment
9663     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9664     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9665     Set flangeEdges(1) = segment
9666     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9667     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9668     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
9669     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9678     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9681     doc.ClearSelection2 True
9682     StartSketch "XY", Nothing, 0.0#
9683     p = LocalPoint(0.0#, 0.0#, 0.0#)
9684     q = LocalPoint(0.1#, 0.06#, 0.0#)
9685     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9686     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9688     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9689     EndEntity
9690     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9691     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9692     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9694     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9696     doc.SketchManager.InsertSketch True
9697     Set feature = NewestFeature()
9698     Remember "0", feature
9699     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9702     doc.ClearSelection2 True
9703     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9704     Remember "1", feature
9705     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9708     doc.ClearSelection2 True
9709     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9710     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9711     Set flangeEdges(0) = segment
9712     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9713     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9714     Set flangeEdges(1) = segment
9715     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9716     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9717     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
9718     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9727     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9728     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9730     doc.ClearSelection2 True
9731     StartSketch "XY", Nothing, 0.0#
9732     p = LocalPoint(0.0#, 0.0#, 0.0#)
9733     q = LocalPoint(0.1#, 0.06#, 0.0#)
9734     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9735     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9737     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9738     EndEntity
9739     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9740     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9741     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9743     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9745     doc.SketchManager.InsertSketch True
9746     Set feature = NewestFeature()
9747     Remember "0", feature
9748     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9751     doc.ClearSelection2 True
9752     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9753     Remember "1", feature
9754     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9757     doc.ClearSelection2 True
9758     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9759     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9760     Set flangeEdges(0) = segment
9761     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9762     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9763     Set flangeEdges(1) = segment
9764     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9765     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9766     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
9767     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9776     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9779     doc.ClearSelection2 True
9780     StartSketch "XY", Nothing, 0.0#
9781     p = LocalPoint(0.0#, 0.0#, 0.0#)
9782     q = LocalPoint(0.1#, 0.06#, 0.0#)
9783     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9784     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9786     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9787     EndEntity
9788     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9789     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9790     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9792     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9794     doc.SketchManager.InsertSketch True
9795     Set feature = NewestFeature()
9796     Remember "0", feature
9797     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9800     doc.ClearSelection2 True
9801     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9802     Remember "1", feature
9803     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9806     doc.ClearSelection2 True
9807     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9808     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9809     Set flangeEdges(0) = segment
9810     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9811     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9812     Set flangeEdges(1) = segment
9813     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9814     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#, 0)
9815     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
9816     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9825     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9828     doc.ClearSelection2 True
9829     StartSketch "XY", Nothing, 0.0#
9830     p = LocalPoint(0.0#, 0.0#, 0.0#)
9831     q = LocalPoint(0.1#, 0.06#, 0.0#)
9832     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9833     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9835     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9836     EndEntity
9837     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9838     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9839     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9841     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9843     doc.SketchManager.InsertSketch True
9844     Set feature = NewestFeature()
9845     Remember "0", feature
9846     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9849     doc.ClearSelection2 True
9850     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9851     Remember "1", feature
9852     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9855     doc.ClearSelection2 True
9856     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9857     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9858     Set flangeEdges(0) = segment
9859     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9860     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9861     Set flangeEdges(1) = segment
9862     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9863     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#, 0)
9864     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9865     Remember "2", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9874     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9875     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9877     doc.ClearSelection2 True
9878     StartSketch "XY", Nothing, 0.0#
9879     p = LocalPoint(0.0#, 0.0#, 0.0#)
9880     q = LocalPoint(0.1#, 0.06#, 0.0#)
9881     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9882     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9884     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9885     EndEntity
9886     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9887     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9888     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9890     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9892     doc.SketchManager.InsertSketch True
9893     Set feature = NewestFeature()
9894     Remember "0", feature
9895     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9898     doc.ClearSelection2 True
9899     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9900     Remember "1", feature
9901     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9904     doc.ClearSelection2 True
9905     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9906     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9907     Remember "2", feature
9908     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9911     doc.ClearSelection2 True
9912     p = Array(0.05#, 0.06#, 0.022#)
9913     p(2) = FlangeTop(p(2), 2, 1)
9914     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9915     Remember "3", feature
End Sub

Private Sub Build57()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9924     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9927     doc.ClearSelection2 True
9928     StartSketch "XY", Nothing, 0.0#
9929     p = LocalPoint(0.0#, 0.0#, 0.0#)
9930     q = LocalPoint(0.1#, 0.06#, 0.0#)
9931     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9932     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9934     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9935     EndEntity
9936     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9937     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9938     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9940     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9942     doc.SketchManager.InsertSketch True
9943     Set feature = NewestFeature()
9944     Remember "0", feature
9945     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9948     doc.ClearSelection2 True
9949     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9950     Remember "1", feature
9951     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9954     doc.ClearSelection2 True
9955     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9956     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9957     Remember "2", feature
9958     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9961     doc.ClearSelection2 True
9962     p = Array(0.05#, 0.06#, 0.022#)
9963     p(2) = FlangeTop(p(2), 2, 1)
9964     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9965     Remember "3", feature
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
9986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9989     doc.ClearSelection2 True
9990     StartSketch "XY", Nothing, 0.0#
9991     p = LocalPoint(0.0#, 0.0#, 0.0#)
9992     q = LocalPoint(0.1#, 0.06#, 0.0#)
9993     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9994     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9996     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9997     EndEntity
9998     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9999     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10000     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10002     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10004     doc.SketchManager.InsertSketch True
10005     Set feature = NewestFeature()
10006     Remember "0", feature
10007     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10010     doc.ClearSelection2 True
10011     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10012     Remember "1", feature
10013     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10016     doc.ClearSelection2 True
10017     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10018     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10019     Remember "2", feature
10020     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10023     doc.ClearSelection2 True
10024     p = Array(0.05#, 0.06#, 0.022#)
10025     p(2) = FlangeTop(p(2), 2, 1)
10026     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
10027     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10036     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10039     doc.ClearSelection2 True
10040     StartSketch "XY", Nothing, 0.0#
10041     p = LocalPoint(0.0#, 0.0#, 0.0#)
10042     q = LocalPoint(0.1#, 0.06#, 0.0#)
10043     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10044     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10046     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10047     EndEntity
10048     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10049     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10050     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10054     doc.SketchManager.InsertSketch True
10055     Set feature = NewestFeature()
10056     Remember "0", feature
10057     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10060     doc.ClearSelection2 True
10061     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10062     Remember "1", feature
10063     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10066     doc.ClearSelection2 True
10067     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10068     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10069     Remember "2", feature
10070     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10073     doc.ClearSelection2 True
10074     p = Array(0.05#, 0.06#, 0.022#)
10075     p(2) = FlangeTop(p(2), 2, 1)
10076     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
10077     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10086     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10089     doc.ClearSelection2 True
10090     StartSketch "XY", Nothing, 0.0#
10091     p = LocalPoint(0.0#, 0.0#, 0.0#)
10092     q = LocalPoint(0.1#, 0.06#, 0.0#)
10093     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10094     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10096     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10097     EndEntity
10098     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10099     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10100     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10102     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10104     doc.SketchManager.InsertSketch True
10105     Set feature = NewestFeature()
10106     Remember "0", feature
10107     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10110     doc.ClearSelection2 True
10111     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10112     Remember "1", feature
10113     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10116     doc.ClearSelection2 True
10117     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10118     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10119     Set flangeEdges(0) = segment
10120     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10121     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10122     Set flangeEdges(1) = segment
10123     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10124     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10125     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
10126     Remember "2", feature
10127     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10130     doc.ClearSelection2 True
10131     Set feature = FoldedFlatPattern()
10132     Remember "3", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10144     doc.ClearSelection2 True
10145     StartSketch "XY", Nothing, 0.0#
10146     p = LocalPoint(0.0#, 0.0#, 0.0#)
10147     q = LocalPoint(0.1#, 0.06#, 0.0#)
10148     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10149     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10151     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10152     EndEntity
10153     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10154     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10155     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10157     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10159     doc.SketchManager.InsertSketch True
10160     Set feature = NewestFeature()
10161     Remember "0", feature
10162     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10165     doc.ClearSelection2 True
10166     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10167     Remember "1", feature
10168     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10171     doc.ClearSelection2 True
10172     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10173     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#, 0)
10174     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10183     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10186     doc.ClearSelection2 True
10187     StartSketch "XY", Nothing, 0.0#
10188     p = LocalPoint(0.0#, 0.0#, 0.0#)
10189     q = LocalPoint(0.1#, 0.06#, 0.0#)
10190     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10191     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10193     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10194     EndEntity
10195     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10196     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10197     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10199     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10201     doc.SketchManager.InsertSketch True
10202     Set feature = NewestFeature()
10203     Remember "0", feature
10204     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10207     doc.ClearSelection2 True
10208     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10209     Remember "1", feature
10210     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10213     doc.ClearSelection2 True
10214     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10215     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
10216     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10225     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10228     doc.ClearSelection2 True
10229     StartSketch "XY", Nothing, 0.0#
10230     p = LocalPoint(0.0#, 0.0#, 0.0#)
10231     q = LocalPoint(0.1#, 0.06#, 0.0#)
10232     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10233     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10235     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10236     EndEntity
10237     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10238     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10239     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10241     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10243     doc.SketchManager.InsertSketch True
10244     Set feature = NewestFeature()
10245     Remember "0", feature
10246     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10249     doc.ClearSelection2 True
10250     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10251     Remember "1", feature
10252     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10255     doc.ClearSelection2 True
10256     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10257     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
10258     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10267     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10270     doc.ClearSelection2 True
10271     StartSketch "XY", Nothing, 0.0#
10272     p = LocalPoint(0.0#, 0.0#, 0.0#)
10273     q = LocalPoint(0.1#, 0.06#, 0.0#)
10274     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10275     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10277     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10278     EndEntity
10279     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10280     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10281     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10283     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10285     doc.SketchManager.InsertSketch True
10286     Set feature = NewestFeature()
10287     Remember "0", feature
10288     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10291     doc.ClearSelection2 True
10292     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10293     Remember "1", feature
10294     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10297     doc.ClearSelection2 True
10298     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10299     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0)
10300     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10308     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10311     doc.ClearSelection2 True
10312     StartSketch "XY", Nothing, 0.0#
10313     p = LocalPoint(0.0#, 0.0#, 0.0#)
10314     q = LocalPoint(0.1#, 0.06#, 0.0#)
10315     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10316     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10318     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10319     EndEntity
10320     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10321     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10322     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10324     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10326     doc.SketchManager.InsertSketch True
10327     Set feature = NewestFeature()
10328     Remember "0", feature
10329     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10332     doc.ClearSelection2 True
10333     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10334     Remember "1", feature
10335     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10338     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10340     doc.ClearSelection2 True
10341     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
10342     Set feature = BreakCornerFeature(0.003#)
10343     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10351     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10354     doc.ClearSelection2 True
10355     StartSketch "XY", Nothing, 0.0#
10356     p = LocalPoint(0.0#, 0.0#, 0.0#)
10357     q = LocalPoint(0.1#, 0.06#, 0.0#)
10358     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10359     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10361     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10362     EndEntity
10363     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10364     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10365     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10367     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10369     doc.SketchManager.InsertSketch True
10370     Set feature = NewestFeature()
10371     Remember "0", feature
10372     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10375     doc.ClearSelection2 True
10376     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10377     Remember "1", feature
10378     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10381     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10383     doc.ClearSelection2 True
10384     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
10385     Set feature = BreakCornerFeature(0.005#)
10386     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10394     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10397     doc.ClearSelection2 True
10398     StartSketch "XY", Nothing, 0.0#
10399     p = LocalPoint(0.0#, 0.0#, 0.0#)
10400     q = LocalPoint(0.1#, 0.06#, 0.0#)
10401     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10402     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10404     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10405     EndEntity
10406     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10407     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10408     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10410     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10412     doc.SketchManager.InsertSketch True
10413     Set feature = NewestFeature()
10414     Remember "0", feature
10415     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10418     doc.ClearSelection2 True
10419     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10420     Remember "1", feature
10421     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
10426     doc.ClearSelection2 True
10427     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
10428     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
10429     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
10430     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
10431     Set feature = BreakCornerFeature(0.003#)
10432     Remember "2", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10441     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10444     doc.ClearSelection2 True
10445     StartSketch "XY", Nothing, 0.0#
10446     p = LocalPoint(0.0#, 0.0#, 0.0#)
10447     q = LocalPoint(0.1#, 0.06#, 0.0#)
10448     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10449     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10451     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10452     EndEntity
10453     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10454     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10455     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10457     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10459     doc.SketchManager.InsertSketch True
10460     Set feature = NewestFeature()
10461     Remember "0", feature
10462     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10465     doc.ClearSelection2 True
10466     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10467     Remember "1", feature
10468     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10471     doc.ClearSelection2 True
10472     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10473     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10475     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10476     Remember "hole", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10487     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10490     doc.ClearSelection2 True
10491     StartSketch "XY", Nothing, 0.0#
10492     p = LocalPoint(0.0#, 0.0#, 0.0#)
10493     q = LocalPoint(0.1#, 0.06#, 0.0#)
10494     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10495     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10497     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10498     EndEntity
10499     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10500     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10501     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10503     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10505     doc.SketchManager.InsertSketch True
10506     Set feature = NewestFeature()
10507     Remember "0", feature
10508     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10511     doc.ClearSelection2 True
10512     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10513     Remember "1", feature
10514     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10517     doc.ClearSelection2 True
10518     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10519     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10521     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10522     Remember "hole", feature
10523     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10526     doc.ClearSelection2 True
10527     Set axis1 = WorldAxis(1, 0, 0)
10528     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10530     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10532     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10534     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10535     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10537     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10539     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10540     Remember "pattern", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10551     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10554     doc.ClearSelection2 True
10555     StartSketch "XY", Nothing, 0.0#
10556     p = LocalPoint(0.0#, 0.0#, 0.0#)
10557     q = LocalPoint(0.1#, 0.06#, 0.0#)
10558     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10559     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10561     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10562     EndEntity
10563     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10564     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10565     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10567     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10569     doc.SketchManager.InsertSketch True
10570     Set feature = NewestFeature()
10571     Remember "0", feature
10572     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10575     doc.ClearSelection2 True
10576     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10577     Remember "1", feature
10578     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10581     doc.ClearSelection2 True
10582     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10583     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10585     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10586     Remember "hole", feature
10587     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10590     doc.ClearSelection2 True
10591     Set axis1 = WorldAxis(1, 0, 0)
10592     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10594     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10596     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10598     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10599     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10601     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10603     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10604     Remember "pattern", feature
10605     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
10606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10608     doc.ClearSelection2 True
10609     Set feature = ReferencePlane("YZ", 0.05#)
10610     Remember "4", feature
10611     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
10612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10614     doc.ClearSelection2 True
10615     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
10617     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10619     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
10620     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10622     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
10623     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10625     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
10627     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
10628     Remember "5", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
10639     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10642     doc.ClearSelection2 True
10643     StartSketch "XY", Nothing, 0.0#
10644     p = LocalPoint(0.0#, 0.0#, 0.0#)
10645     q = LocalPoint(0.1#, 0.06#, 0.0#)
10646     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10647     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10649     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10650     EndEntity
10651     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10652     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10653     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10657     doc.SketchManager.InsertSketch True
10658     Set feature = NewestFeature()
10659     Remember "0", feature
10660     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10663     doc.ClearSelection2 True
10664     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10665     Remember "1", feature
10666     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10669     doc.ClearSelection2 True
10670     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
10671     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10673     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10674     Remember "hole", feature
10675     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
10676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10678     doc.ClearSelection2 True
10679     Set axis1 = WorldAxis(1, 0, 0)
10680     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10682     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10684     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10686     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
10687     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10689     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10691     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
10692     Remember "pattern", feature
10693     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
10694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10696     doc.ClearSelection2 True
10697     Set feature = ReferencePlane("YZ", 0.05#)
10698     Remember "4", feature
10699     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
10700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10702     doc.ClearSelection2 True
10703     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
10705     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10707     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
10708     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10710     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
10711     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10713     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
10715     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
10716     Remember "5", feature
10717     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10720     doc.ClearSelection2 True
10721     Set feature = FoldedFlatPattern()
10722     Remember "6", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
10728     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10731     doc.ClearSelection2 True
10732     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10733     Set feature = InsertComponent("P01a", "block", transform, True)
10734     Remember "0", feature
10735     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10738     doc.ClearSelection2 True
10739     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10740     Set feature = InsertComponent("P02a", "ring", transform, False)
10741     Remember "1", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
10747     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10750     doc.ClearSelection2 True
10751     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10752     Set feature = InsertComponent("P01a", "block", transform, True)
10753     Remember "0", feature
10754     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10757     doc.ClearSelection2 True
10758     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10759     Set feature = InsertComponent("P02a", "ring", transform, False)
10760     Remember "1", feature
10761     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
10762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10764     doc.ClearSelection2 True
10765     Set feature = components("block")
10766     Ground feature, False
10767     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
10773     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10776     doc.ClearSelection2 True
10777     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10778     Set feature = InsertComponent("P01a", "block", transform, True)
10779     Remember "0", feature
10780     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10783     doc.ClearSelection2 True
10784     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10785     Set feature = InsertComponent("P02a", "ring", transform, False)
10786     Remember "1", feature
10787     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
10788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10790     doc.ClearSelection2 True
10791     Set feature = components("ring")
10792     Ground feature, True
10793     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
10799     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10802     doc.ClearSelection2 True
10803     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10804     Set feature = InsertComponent("P01a", "block", transform, True)
10805     Remember "0", feature
10806     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10809     doc.ClearSelection2 True
10810     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10811     Set feature = InsertComponent("P02a", "ring", transform, False)
10812     Remember "1", feature
10813     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
10814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10816     doc.ClearSelection2 True
10817     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
10819     feature.Visible = 0
10820     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
10826     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10829     doc.ClearSelection2 True
10830     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10831     Set feature = InsertComponent("P01a", "block", transform, True)
10832     Remember "0", feature
10833     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10836     doc.ClearSelection2 True
10837     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10838     Set feature = InsertComponent("P02a", "ring", transform, False)
10839     Remember "1", feature
10840     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
10841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10843     doc.ClearSelection2 True
10844     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
10846     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
10847     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10853     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10856     doc.ClearSelection2 True
10857     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10858     Set feature = InsertComponent("P01a", "block", transform, True)
10859     Remember "0", feature
10860     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10863     doc.ClearSelection2 True
10864     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10865     Set feature = InsertComponent("P02a", "ring", transform, False)
10866     Remember "1", feature
10867     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10870     doc.ClearSelection2 True
10871     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10873     doc.ClearSelection2 True
10874     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10875     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10876     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10877     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10883     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10886     doc.ClearSelection2 True
10887     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10888     Set feature = InsertComponent("P01a", "block", transform, True)
10889     Remember "0", feature
10890     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10893     doc.ClearSelection2 True
10894     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10895     Set feature = InsertComponent("P02a", "ring", transform, False)
10896     Remember "1", feature
10897     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10900     doc.ClearSelection2 True
10901     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10903     doc.ClearSelection2 True
10904     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10905     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10906     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10907     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10913     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10916     doc.ClearSelection2 True
10917     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10918     Set feature = InsertComponent("P01a", "block", transform, True)
10919     Remember "0", feature
10920     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10923     doc.ClearSelection2 True
10924     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10925     Set feature = InsertComponent("P02a", "ring", transform, False)
10926     Remember "1", feature
10927     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10930     doc.ClearSelection2 True
10931     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10933     doc.ClearSelection2 True
10934     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10935     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10936     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10937     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10943     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10946     doc.ClearSelection2 True
10947     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10948     Set feature = InsertComponent("P01a", "block", transform, True)
10949     Remember "0", feature
10950     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10953     doc.ClearSelection2 True
10954     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10955     Set feature = InsertComponent("P02a", "ring", transform, False)
10956     Remember "1", feature
10957     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10960     doc.ClearSelection2 True
10961     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10963     doc.ClearSelection2 True
10964     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10965     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10966     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10967     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10973     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10976     doc.ClearSelection2 True
10977     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10978     Set feature = InsertComponent("P01a", "block", transform, True)
10979     Remember "0", feature
10980     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10983     doc.ClearSelection2 True
10984     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10985     Set feature = InsertComponent("P02a", "ring", transform, False)
10986     Remember "1", feature
10987     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10990     doc.ClearSelection2 True
10991     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10993     doc.ClearSelection2 True
10994     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10995     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10996     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10997     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
11003     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11006     doc.ClearSelection2 True
11007     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11008     Set feature = InsertComponent("P01a", "block", transform, True)
11009     Remember "0", feature
11010     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11013     doc.ClearSelection2 True
11014     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11015     Set feature = InsertComponent("P02a", "ring", transform, False)
11016     Remember "1", feature
11017     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11020     doc.ClearSelection2 True
11021     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11023     doc.ClearSelection2 True
11024     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
11025     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
11026     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
11027     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
11033     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11036     doc.ClearSelection2 True
11037     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11038     Set feature = InsertComponent("P03a", "P03a", transform, True)
11039     Remember "0", feature
11040     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11043     doc.ClearSelection2 True
11044     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11045     Set feature = InsertComponent("P16a", "P16a", transform, False)
11046     Remember "1", feature
11047     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11050     doc.ClearSelection2 True
11051     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11053     doc.ClearSelection2 True
11054     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11055     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11056     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11057     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11059     doc.ClearSelection2 True
11060     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11061     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11062     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11063     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
11069     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11072     doc.ClearSelection2 True
11073     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11074     Set feature = InsertComponent("P03a", "P03a", transform, True)
11075     Remember "0", feature
11076     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11079     doc.ClearSelection2 True
11080     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11081     Set feature = InsertComponent("P16a", "P16a", transform, False)
11082     Remember "1", feature
11083     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11086     doc.ClearSelection2 True
11087     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11089     doc.ClearSelection2 True
11090     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11091     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11092     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11093     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11095     doc.ClearSelection2 True
11096     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11097     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11098     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11099     Remember "2", feature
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
11111     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11114     doc.ClearSelection2 True
11115     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11116     Set feature = InsertComponent("P01a", "P01a", transform, True)
11117     Remember "0", feature
11118     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11121     doc.ClearSelection2 True
11122     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11123     Set feature = InsertComponent("P16a", "P16a", transform, False)
11124     Remember "1", feature
11125     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11128     doc.ClearSelection2 True
11129     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11130     tangentTry = 0
11131     tangentAlign = 1
11132     tangentLog = ""
11133     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11135         doc.ClearSelection2 True
11136         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11137         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11138         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11139         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
11140         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
11141         If tangentOk Then Exit Do
11142         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
11143         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11145         doc.EditUndo2 1
11146         tangentAlign = 1 - tangentAlign
11147         tangentTry = tangentTry + 1
    Loop
11149     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
11150     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
11151     Remember "2", feature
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
11163     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11166     doc.ClearSelection2 True
11167     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11168     Set feature = InsertComponent("P01a", "P01a", transform, True)
11169     Remember "0", feature
11170     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11173     doc.ClearSelection2 True
11174     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11175     Set feature = InsertComponent("P16a", "P16a", transform, False)
11176     Remember "1", feature
11177     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11180     doc.ClearSelection2 True
11181     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11182     tangentTry = 0
11183     tangentAlign = 0
11184     tangentLog = ""
11185     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11187         doc.ClearSelection2 True
11188         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11189         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11190         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11191         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
11192         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
11193         If tangentOk Then Exit Do
11194         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
11195         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11197         doc.EditUndo2 1
11198         tangentAlign = 1 - tangentAlign
11199         tangentTry = tangentTry + 1
    Loop
11201     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
11202     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
11203     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
11212     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11215     doc.ClearSelection2 True
11216     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11217     Set feature = InsertComponent("P01a", "block", transform, True)
11218     Remember "0", feature
11219     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11222     doc.ClearSelection2 True
11223     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11224     Set feature = InsertComponent("P02a", "ring", transform, False)
11225     Remember "1", feature
11226     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
11227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11229     doc.ClearSelection2 True
11230     Set axis1 = WorldAxis(1, 0, 0)
11231     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11233     doc.ClearSelection2 True
11234     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
11236     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
11238     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
11240     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11242     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11244     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11246     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
11247     Remember "2", feature
End Sub

Private Sub Build91()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
11256     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11259     doc.ClearSelection2 True
11260     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11261     Set feature = InsertComponent("P01a", "block", transform, True)
11262     Remember "0", feature
11263     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11266     doc.ClearSelection2 True
11267     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11268     Set feature = InsertComponent("P02a", "ring", transform, False)
11269     Remember "1", feature
11270     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
11271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11273     doc.ClearSelection2 True
11274     Set axis1 = WorldAxis(1, 0, 0)
11275     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11277     doc.ClearSelection2 True
11278     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
11280     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
11282     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
11284     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11286     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11288     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11290     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
11291     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
11297     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11300     doc.ClearSelection2 True
11301     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11302     Set feature = InsertComponent("P01a", "block", transform, True)
11303     Remember "0", feature
11304     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11307     doc.ClearSelection2 True
11308     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11309     Set feature = InsertComponent("P02a", "ring", transform, False)
11310     Remember "1", feature
11311     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
11312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11314     doc.ClearSelection2 True
11315     AddConfigurationState "second", Array("ring"), "master"
11316     Set feature = lastFeature
11317     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
11323     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11326     doc.ClearSelection2 True
11327     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11328     Set feature = InsertComponent("P01a", "block", transform, True)
11329     Remember "0", feature
11330     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11333     doc.ClearSelection2 True
11334     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11335     Set feature = InsertComponent("P02a", "ring", transform, False)
11336     Remember "1", feature
11337     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
11338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11340     doc.ClearSelection2 True
11341     AddConfigurationState "second", Array("ring"), "second"
11342     Set feature = lastFeature
11343     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
11349     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11352     doc.ClearSelection2 True
11353     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11354     Set feature = InsertComponent("P01a", "block", transform, True)
11355     Remember "0", feature
11356     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11359     doc.ClearSelection2 True
11360     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11361     Set feature = InsertComponent("P02a", "ring", transform, False)
11362     Remember "1", feature
11363     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
11364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11366     doc.ClearSelection2 True
11367     AddDisplayStateState "View1", Array("ring"), "Default"
11368     Set feature = lastFeature
11369     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim transform As Variant
11375     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11378     doc.ClearSelection2 True
11379     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11380     Set feature = InsertComponent("P01a", "block", transform, True)
11381     Remember "0", feature
11382     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11385     doc.ClearSelection2 True
11386     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11387     Set feature = InsertComponent("P02a", "ring", transform, False)
11388     Remember "1", feature
11389     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
11390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11392     doc.ClearSelection2 True
11393     AddDisplayStateState "View1", Array("ring"), "View1"
11394     Set feature = lastFeature
11395     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
11402     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11405     doc.ClearSelection2 True
11406     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11407     Set feature = InsertComponent("P01a", "block", transform, True)
11408     Remember "0", feature
11409     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11412     doc.ClearSelection2 True
11413     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11414     Set feature = InsertComponent("P02a", "ring", transform, False)
11415     Remember "1", feature
11416     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
11417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11419     doc.ClearSelection2 True
11420     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
11422     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
11424     doc.GraphicsRedraw2
11425     Set feature = lastFeature
11426     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
11433     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11436     doc.ClearSelection2 True
11437     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11438     Set feature = InsertComponent("P01a", "block", transform, True)
11439     Remember "0", feature
11440     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11443     doc.ClearSelection2 True
11444     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11445     Set feature = InsertComponent("P02a", "ring", transform, False)
11446     Remember "1", feature
11447     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
11448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11450     doc.ClearSelection2 True
11451     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
11453     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
11455     doc.GraphicsRedraw2
11456     Set feature = lastFeature
11457     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim transform As Variant
11463     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11466     doc.ClearSelection2 True
11467     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11468     Set feature = InsertComponent("P01a", "block", transform, True)
11469     Remember "0", feature
11470     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11473     doc.ClearSelection2 True
11474     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
11475     Set feature = InsertComponent("P01a", "block2", transform, False)
11476     Remember "1", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim transform As Variant
11482     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11485     doc.ClearSelection2 True
11486     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11487     Set feature = InsertComponent("P01a", "block", transform, True)
11488     Remember "0", feature
11489     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 20], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""X"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11492     doc.ClearSelection2 True
11493     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.04#, 0.0#, 0.02#, 1, 0, 0, 0)
11494     Set feature = InsertComponent("P01a", "block2", transform, False)
11495     Remember "1", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim transform As Variant
11501     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11504     doc.ClearSelection2 True
11505     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11506     Set feature = InsertComponent("P01a", "block", transform, True)
11507     Remember "0", feature
11508     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Y"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11511     doc.ClearSelection2 True
11512     transform = Array(0.0#, 0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
11513     Set feature = InsertComponent("P01a", "block2", transform, False)
11514     Remember "1", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim transform As Variant
11520     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11523     doc.ClearSelection2 True
11524     BeginSubassembly "A12-sub"
11525     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11528     doc.ClearSelection2 True
11529     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11530     Set feature = InsertComponent("P01a", "block", transform, True)
11531     Remember "0", feature
11532     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11535     doc.ClearSelection2 True
11536     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11537     Set feature = InsertComponent("P16a", "pin", transform, True)
11538     Remember "1", feature
11539     EndSubassembly "A12-sub"
11540     Set feature = doc
11541     Remember "0", feature
11542     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11545     doc.ClearSelection2 True
11546     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11547     Set feature = InsertComponent("P02a", "ring", transform, True)
11548     Remember "1", feature
11549     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11552     doc.ClearSelection2 True
11553     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11554     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
11555     Remember "2", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim transform As Variant
11561     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11564     doc.ClearSelection2 True
11565     BeginSubassembly "A12-sub"
11566     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11569     doc.ClearSelection2 True
11570     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11571     Set feature = InsertComponent("P01a", "block", transform, True)
11572     Remember "0", feature
11573     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11576     doc.ClearSelection2 True
11577     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11578     Set feature = InsertComponent("P16a", "pin", transform, True)
11579     Remember "1", feature
11580     EndSubassembly "A12-sub"
11581     Set feature = doc
11582     Remember "0", feature
11583     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11586     doc.ClearSelection2 True
11587     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11588     Set feature = InsertComponent("P02a", "ring", transform, True)
11589     Remember "1", feature
11590     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": true, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11593     doc.ClearSelection2 True
11594     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11595     Set feature = InsertSubassembly("A12-sub", "sub", transform, True)
11596     Remember "2", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim transform As Variant
11602     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11605     doc.ClearSelection2 True
11606     BeginSubassembly "A12-sub"
11607     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11610     doc.ClearSelection2 True
11611     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11612     Set feature = InsertComponent("P01a", "block", transform, True)
11613     Remember "0", feature
11614     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11617     doc.ClearSelection2 True
11618     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11619     Set feature = InsertComponent("P16a", "pin", transform, True)
11620     Remember "1", feature
11621     EndSubassembly "A12-sub"
11622     Set feature = doc
11623     Remember "0", feature
11624     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11627     doc.ClearSelection2 True
11628     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11629     Set feature = InsertComponent("P02a", "ring", transform, True)
11630     Remember "1", feature
11631     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11634     doc.ClearSelection2 True
11635     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
11636     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
11637     Remember "2", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim transform As Variant
11643     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11646     doc.ClearSelection2 True
11647     BeginSubassembly "A13-pair"
11648     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11651     doc.ClearSelection2 True
11652     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11653     Set feature = InsertComponent("P01a", "block", transform, True)
11654     Remember "0", feature
11655     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11658     doc.ClearSelection2 True
11659     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11660     Set feature = InsertComponent("P16a", "pin", transform, True)
11661     Remember "1", feature
11662     EndSubassembly "A13-pair"
11663     Set feature = doc
11664     Remember "0", feature
11665     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11668     doc.ClearSelection2 True
11669     BeginSubassembly "A13-mid"
11670     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11673     doc.ClearSelection2 True
11674     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11675     Set feature = InsertComponent("P02a", "ring", transform, True)
11676     Remember "0", feature
11677     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11680     doc.ClearSelection2 True
11681     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11682     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
11683     Remember "1", feature
11684     EndSubassembly "A13-mid"
11685     Set feature = doc
11686     Remember "1", feature
11687     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11690     doc.ClearSelection2 True
11691     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11692     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
11693     Remember "2", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim transform As Variant
11699     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11702     doc.ClearSelection2 True
11703     BeginSubassembly "A13-pair"
11704     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11707     doc.ClearSelection2 True
11708     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11709     Set feature = InsertComponent("P01a", "block", transform, True)
11710     Remember "0", feature
11711     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11714     doc.ClearSelection2 True
11715     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11716     Set feature = InsertComponent("P16a", "pin", transform, True)
11717     Remember "1", feature
11718     EndSubassembly "A13-pair"
11719     Set feature = doc
11720     Remember "0", feature
11721     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
11722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11724     doc.ClearSelection2 True
11725     BeginSubassembly "A13-mid"
11726     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11729     doc.ClearSelection2 True
11730     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11731     Set feature = InsertComponent("P02a", "ring", transform, True)
11732     Remember "0", feature
11733     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11736     doc.ClearSelection2 True
11737     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11738     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
11739     Remember "1", feature
11740     EndSubassembly "A13-mid"
11741     Set feature = doc
11742     Remember "1", feature
11743     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11746     doc.ClearSelection2 True
11747     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11748     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
11749     Remember "2", feature
11750     apiInputs = "op=3 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [80, 0, 0], ""grounded"": false, ""name"": ""mid2"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11753     doc.ClearSelection2 True
11754     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.08#, 0.0#, 0.0#, 1, 0, 0, 0)
11755     Set feature = InsertSubassembly("A13-mid", "mid2", transform, False)
11756     Remember "3", feature
End Sub

Private Sub Build106()
    Dim feature As Object
    Dim transform As Variant
11762     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11765     doc.ClearSelection2 True
11766     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11767     Set feature = InsertComponent("P01a", "block", transform, True)
11768     Remember "0", feature
11769     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11772     doc.ClearSelection2 True
11773     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11774     Set feature = InsertComponent("P01a", "block2", transform, False)
11775     Remember "1", feature
11776     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11779     doc.ClearSelection2 True
11780     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11782     doc.ClearSelection2 True
11783     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11784     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11785     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11786     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11787     Remember "2", feature
11788     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11791     doc.ClearSelection2 True
11792     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11794     doc.ClearSelection2 True
11795     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11796     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11797     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11798     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11799     Remember "3", feature
11800     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11803     doc.ClearSelection2 True
11804     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11806     doc.ClearSelection2 True
11807     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11808     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
11809     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11810     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11811     Remember "4", feature
End Sub

Private Sub Build107()
    Dim feature As Object
    Dim transform As Variant
11817     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11820     doc.ClearSelection2 True
11821     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11822     Set feature = InsertComponent("P01a", "block", transform, True)
11823     Remember "0", feature
11824     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [5, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11827     doc.ClearSelection2 True
11828     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.005#, 0.0#, 0.01#, 1, 0, 0, 0)
11829     Set feature = InsertComponent("P01a", "block2", transform, False)
11830     Remember "1", feature
11831     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11834     doc.ClearSelection2 True
11835     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11837     doc.ClearSelection2 True
11838     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11839     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11840     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11841     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11842     Remember "2", feature
11843     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
11844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11846     doc.ClearSelection2 True
11847     callInputs = "mate block2-rigid-2 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11849     doc.ClearSelection2 True
11850     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11851     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11852     Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower", 5, 0, False, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11853     If feature Is Nothing Then
11854         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
11856         doc.ClearSelection2 True
11857         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11858         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11859         Set feature = TryMate("block2-rigid-2", 1, "limits 0", 5, 0, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11860         If Not feature Is Nothing Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
11862     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11863     If PoseError("block2") > 0.00001 Then
11864         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
11866         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
11868         doc.ClearSelection2 True
11869         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11870         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11871         Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower, flip", 5, 0, True, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11872         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
11874             doc.ClearSelection2 True
11875             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11876             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
11877             Set feature = TryMate("block2-rigid-2", 1, "limits 0, flip", 5, 0, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
11879         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-rigid-2"
11880         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
11882     Remember "3", feature
11883     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11886     doc.ClearSelection2 True
11887     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11889     doc.ClearSelection2 True
11890     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11891     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
11892     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11893     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11894     Remember "4", feature
End Sub

Private Sub Build108()
    Dim feature As Object
    Dim transform As Variant
11900     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11903     doc.ClearSelection2 True
11904     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11905     Set feature = InsertComponent("P01a", "block", transform, True)
11906     Remember "0", feature
11907     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11910     doc.ClearSelection2 True
11911     transform = Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
11912     Set feature = InsertComponent("P01a", "block2", transform, False)
11913     Remember "1", feature
11914     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11917     doc.ClearSelection2 True
11918     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11920     doc.ClearSelection2 True
11921     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11922     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11923     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11924     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
11925     Remember "2", feature
11926     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11929     doc.ClearSelection2 True
11930     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11932     doc.ClearSelection2 True
11933     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
11934     Pick ComponentGeom("block2", "face", -0.01#, 0.0#, 0.005#, -1, 0, 0), True, 1
11935     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11936     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
11937     Remember "3", feature
11938     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11941     doc.ClearSelection2 True
11942     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11944     doc.ClearSelection2 True
11945     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
11946     Pick ComponentGeom("block2", "face", 0.0#, -0.015#, 0.005#, 0, -1, 0), True, 1
11947     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11948     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
11949     Remember "4", feature
End Sub

Private Sub Build109()
    Dim feature As Object
    Dim transform As Variant
11955     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11958     doc.ClearSelection2 True
11959     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11960     Set feature = InsertComponent("P02a", "ring", transform, True)
11961     Remember "0", feature
11962     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11965     doc.ClearSelection2 True
11966     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11967     Set feature = InsertComponent("P01a", "block", transform, False)
11968     Remember "1", feature
11969     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11972     doc.ClearSelection2 True
11973     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
11975     doc.ClearSelection2 True
11976     PickReference "block", "Origin", False
11977     PickReference "ring", "Origin", True
11978     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11979     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
11980     Remember "2", feature
11981     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
11982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11984     doc.ClearSelection2 True
11985     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11987     doc.ClearSelection2 True
11988     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
11989     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
11990     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
11991     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
11992     Remember "3", feature
11993     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
11994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11996     doc.ClearSelection2 True
11997     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
11999     doc.ClearSelection2 True
12000     PickReference "block", "Right", False
12001     PickReference "ring", "Right", True
12002     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
12003     If feature Is Nothing Then
12004         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12006         doc.ClearSelection2 True
12007         PickReference "block", "Right", False
12008         PickReference "ring", "Right", True
12009         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12010         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12012     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12013     Remember "4", feature
End Sub

Private Sub Build110()
    Dim feature As Object
    Dim transform As Variant
12019     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12022     doc.ClearSelection2 True
12023     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12024     Set feature = InsertComponent("P02a", "ring", transform, True)
12025     Remember "0", feature
12026     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12029     doc.ClearSelection2 True
12030     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12031     Set feature = InsertComponent("P01a", "block", transform, False)
12032     Remember "1", feature
12033     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12036     doc.ClearSelection2 True
12037     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12039     doc.ClearSelection2 True
12040     PickReference "block", "Origin", False
12041     PickReference "ring", "Origin", True
12042     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12043     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12044     Remember "2", feature
12045     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12048     doc.ClearSelection2 True
12049     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12051     doc.ClearSelection2 True
12052     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12053     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12054     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12055     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12056     Remember "3", feature
12057     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12060     doc.ClearSelection2 True
12061     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12063     doc.ClearSelection2 True
12064     PickReference "block", "Right", False
12065     PickReference "ring", "Right", True
12066     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
12067     If feature Is Nothing Then
12068         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12070         doc.ClearSelection2 True
12071         PickReference "block", "Right", False
12072         PickReference "ring", "Right", True
12073         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12074         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12076     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12077     Remember "4", feature
End Sub

Private Sub Build111()
    Dim feature As Object
    Dim transform As Variant
12083     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12086     doc.ClearSelection2 True
12087     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12088     Set feature = InsertComponent("P02a", "ring", transform, True)
12089     Remember "0", feature
12090     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12093     doc.ClearSelection2 True
12094     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12095     Set feature = InsertComponent("P01a", "block", transform, False)
12096     Remember "1", feature
12097     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12100     doc.ClearSelection2 True
12101     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12103     doc.ClearSelection2 True
12104     PickReference "block", "Origin", False
12105     PickReference "ring", "Origin", True
12106     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12107     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12108     Remember "2", feature
12109     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12112     doc.ClearSelection2 True
12113     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12115     doc.ClearSelection2 True
12116     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12117     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12118     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12119     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12120     Remember "3", feature
12121     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 180, ""min"": 0, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12124     doc.ClearSelection2 True
12125     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12127     doc.ClearSelection2 True
12128     PickReference "block", "Right", False
12129     PickReference "ring", "Right", True
12130     Set feature = TryMate("block-revolute-3", 0, "limits 0..3.14159", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 3.141592653589793#, 0.0#, False, False, 0)
12131     If feature Is Nothing Then
12132         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12134         doc.ClearSelection2 True
12135         PickReference "block", "Right", False
12136         PickReference "ring", "Right", True
12137         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12138         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12140     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12141     Remember "4", feature
End Sub

Private Sub Build112()
    Dim feature As Object
    Dim transform As Variant
12147     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12150     doc.ClearSelection2 True
12151     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12152     Set feature = InsertComponent("P01a", "block", transform, True)
12153     Remember "0", feature
12154     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12157     doc.ClearSelection2 True
12158     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12159     Set feature = InsertComponent("P01a", "block2", transform, False)
12160     Remember "1", feature
12161     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12164     doc.ClearSelection2 True
12165     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12167     doc.ClearSelection2 True
12168     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12169     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12170     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12171     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12172     Remember "2", feature
12173     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12176     doc.ClearSelection2 True
12177     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12179     doc.ClearSelection2 True
12180     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12181     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12182     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12183     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12184     Remember "3", feature
12185     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12188     doc.ClearSelection2 True
12189     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12191     doc.ClearSelection2 True
12192     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12193     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12194     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12195     If feature Is Nothing Then
12196         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12198         doc.ClearSelection2 True
12199         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12200         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12201         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12202         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12204     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12205     If PoseError("block2") > 0.00001 Then
12206         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12208         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12210         doc.ClearSelection2 True
12211         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12212         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12213         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12214         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12216             doc.ClearSelection2 True
12217             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12218             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12219             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12221         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12222         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12224     Remember "4", feature
End Sub

Private Sub Build113()
    Dim feature As Object
    Dim transform As Variant
12230     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12233     doc.ClearSelection2 True
12234     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12235     Set feature = InsertComponent("P01a", "block", transform, True)
12236     Remember "0", feature
12237     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12240     doc.ClearSelection2 True
12241     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.02#, 0.0#, 0.01#, 1, 0, 0, 0)
12242     Set feature = InsertComponent("P01a", "block2", transform, False)
12243     Remember "1", feature
12244     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12247     doc.ClearSelection2 True
12248     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12250     doc.ClearSelection2 True
12251     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12252     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12253     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12254     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12255     Remember "2", feature
12256     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12259     doc.ClearSelection2 True
12260     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12262     doc.ClearSelection2 True
12263     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12264     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12265     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12266     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12267     Remember "3", feature
12268     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
12269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12271     doc.ClearSelection2 True
12272     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12274     doc.ClearSelection2 True
12275     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12276     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12277     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12278     If feature Is Nothing Then
12279         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12281         doc.ClearSelection2 True
12282         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12283         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12284         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12285         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12287     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12288     If PoseError("block2") > 0.00001 Then
12289         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12291         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12293         doc.ClearSelection2 True
12294         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12295         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12296         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12297         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12299             doc.ClearSelection2 True
12300             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12301             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12302             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12304         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12305         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12307     Remember "4", feature
End Sub

Private Sub Build114()
    Dim feature As Object
    Dim transform As Variant
12313     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12316     doc.ClearSelection2 True
12317     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12318     Set feature = InsertComponent("P01a", "block", transform, True)
12319     Remember "0", feature
12320     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12321     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12323     doc.ClearSelection2 True
12324     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.01#, 1, 0, 0, 0)
12325     Set feature = InsertComponent("P01a", "block2", transform, False)
12326     Remember "1", feature
12327     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12330     doc.ClearSelection2 True
12331     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12333     doc.ClearSelection2 True
12334     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12335     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12336     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12337     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12338     Remember "2", feature
12339     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12342     doc.ClearSelection2 True
12343     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12345     doc.ClearSelection2 True
12346     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12347     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12348     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12349     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
12350     Remember "3", feature
12351     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 40, ""min"": 0, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 40}, ""kind"": ""assembly""}"
12352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12354     doc.ClearSelection2 True
12355     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12357     doc.ClearSelection2 True
12358     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12359     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12360     Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04", 5, 0, False, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12361     If feature Is Nothing Then
12362         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12364         doc.ClearSelection2 True
12365         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12366         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12367         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12368         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12370     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
12371     If PoseError("block2") > 0.00001 Then
12372         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12374         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12376         doc.ClearSelection2 True
12377         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12378         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12379         Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12380         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12382             doc.ClearSelection2 True
12383             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12384             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12385             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12387         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
12388         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12390     Remember "4", feature
End Sub

Private Sub Build115()
    Dim feature As Object
    Dim transform As Variant
12396     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12399     doc.ClearSelection2 True
12400     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12401     Set feature = InsertComponent("P02a", "ring", transform, True)
12402     Remember "0", feature
12403     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12406     doc.ClearSelection2 True
12407     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12408     Set feature = InsertComponent("P01a", "block", transform, False)
12409     Remember "1", feature
12410     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12413     doc.ClearSelection2 True
12414     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12416     doc.ClearSelection2 True
12417     PickReference "block", "Origin", False
12418     PickReference "ring", "Right", True
12419     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12420     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
12421     Remember "2", feature
12422     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12425     doc.ClearSelection2 True
12426     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12428     doc.ClearSelection2 True
12429     PickReference "block", "Origin", False
12430     PickReference "ring", "Top", True
12431     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12432     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
12433     Remember "3", feature
12434     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12437     doc.ClearSelection2 True
12438     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12440     doc.ClearSelection2 True
12441     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12442     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12443     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12444     If feature Is Nothing Then
12445         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12447         doc.ClearSelection2 True
12448         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12449         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12450         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12451         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12453     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
12454     If PoseError("block") > 0.00001 Then
12455         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12457         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12459         doc.ClearSelection2 True
12460         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12461         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12462         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12463         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12465             doc.ClearSelection2 True
12466             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12467             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12468             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12470         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
12471         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12473     Remember "4", feature
End Sub

Private Sub Build116()
    Dim feature As Object
    Dim transform As Variant
12479     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12482     doc.ClearSelection2 True
12483     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12484     Set feature = InsertComponent("P02a", "ring", transform, True)
12485     Remember "0", feature
12486     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 35], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12489     doc.ClearSelection2 True
12490     transform = Array(0.707106781187#, 0.707106781187#, 0.0#, -0.707106781187#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.035#, 1, 0, 0, 0)
12491     Set feature = InsertComponent("P01a", "block", transform, False)
12492     Remember "1", feature
12493     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12496     doc.ClearSelection2 True
12497     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12499     doc.ClearSelection2 True
12500     PickReference "block", "Origin", False
12501     PickReference "ring", "Right", True
12502     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12503     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
12504     Remember "2", feature
12505     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12508     doc.ClearSelection2 True
12509     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12511     doc.ClearSelection2 True
12512     PickReference "block", "Origin", False
12513     PickReference "ring", "Top", True
12514     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12515     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
12516     Remember "3", feature
12517     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 35}, ""kind"": ""assembly""}"
12518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12520     doc.ClearSelection2 True
12521     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12523     doc.ClearSelection2 True
12524     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12525     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12526     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12527     If feature Is Nothing Then
12528         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12530         doc.ClearSelection2 True
12531         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12532         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12533         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12534         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12536     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
12537     If PoseError("block") > 0.00001 Then
12538         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12540         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12542         doc.ClearSelection2 True
12543         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12544         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12545         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12546         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12548             doc.ClearSelection2 True
12549             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12550             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12551             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12553         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
12554         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12556     Remember "4", feature
End Sub

Private Sub Build117()
    Dim feature As Object
    Dim transform As Variant
12562     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12565     doc.ClearSelection2 True
12566     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12567     Set feature = InsertComponent("P01a", "block", transform, True)
12568     Remember "0", feature
12569     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12572     doc.ClearSelection2 True
12573     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12574     Set feature = InsertComponent("P01a", "block2", transform, False)
12575     Remember "1", feature
12576     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12579     doc.ClearSelection2 True
12580     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12582     doc.ClearSelection2 True
12583     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12584     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12585     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12586     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12587     Remember "2", feature
12588     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12591     doc.ClearSelection2 True
12592     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12594     doc.ClearSelection2 True
12595     PickReference "block", "Right", False
12596     PickReference "block2", "Origin", True
12597     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12598     If feature Is Nothing Then
12599         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12601         doc.ClearSelection2 True
12602         PickReference "block", "Right", False
12603         PickReference "block2", "Origin", True
12604         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12605         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12607     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12608     If PoseError("block2") > 0.00001 Then
12609         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12611         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12613         doc.ClearSelection2 True
12614         PickReference "block", "Right", False
12615         PickReference "block2", "Origin", True
12616         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12617         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12619             doc.ClearSelection2 True
12620             PickReference "block", "Right", False
12621             PickReference "block2", "Origin", True
12622             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12624         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12625         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12627     Remember "3", feature
12628     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
12629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12631     doc.ClearSelection2 True
12632     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12634     doc.ClearSelection2 True
12635     PickReference "block", "Top", False
12636     PickReference "block2", "Origin", True
12637     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12638     If feature Is Nothing Then
12639         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12641         doc.ClearSelection2 True
12642         PickReference "block", "Top", False
12643         PickReference "block2", "Origin", True
12644         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12645         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12647     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12648     If PoseError("block2") > 0.00001 Then
12649         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12651         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12653         doc.ClearSelection2 True
12654         PickReference "block", "Top", False
12655         PickReference "block2", "Origin", True
12656         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12657         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12659             doc.ClearSelection2 True
12660             PickReference "block", "Top", False
12661             PickReference "block2", "Origin", True
12662             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12664         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12665         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12667     Remember "4", feature
12668     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
12669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12671     doc.ClearSelection2 True
12672     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12674     doc.ClearSelection2 True
12675     PickReference "block2", "Right", False
12676     PickReference "block", "Right", True
12677     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12678     If feature Is Nothing Then
12679         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12681         doc.ClearSelection2 True
12682         PickReference "block2", "Right", False
12683         PickReference "block", "Right", True
12684         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12685         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12687     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12688     Remember "5", feature
End Sub

Private Sub Build118()
    Dim feature As Object
    Dim transform As Variant
12694     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12697     doc.ClearSelection2 True
12698     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12699     Set feature = InsertComponent("P01a", "block", transform, True)
12700     Remember "0", feature
12701     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [15, 5, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12704     doc.ClearSelection2 True
12705     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.015#, 0.005#, 0.01#, 1, 0, 0, 0)
12706     Set feature = InsertComponent("P01a", "block2", transform, False)
12707     Remember "1", feature
12708     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12711     doc.ClearSelection2 True
12712     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12714     doc.ClearSelection2 True
12715     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12716     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12717     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12718     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12719     Remember "2", feature
12720     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 15}, ""kind"": ""assembly""}"
12721     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12723     doc.ClearSelection2 True
12724     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12726     doc.ClearSelection2 True
12727     PickReference "block", "Right", False
12728     PickReference "block2", "Origin", True
12729     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12730     If feature Is Nothing Then
12731         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12733         doc.ClearSelection2 True
12734         PickReference "block", "Right", False
12735         PickReference "block2", "Origin", True
12736         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12737         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12739     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12740     If PoseError("block2") > 0.00001 Then
12741         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12743         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12745         doc.ClearSelection2 True
12746         PickReference "block", "Right", False
12747         PickReference "block2", "Origin", True
12748         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12749         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12751             doc.ClearSelection2 True
12752             PickReference "block", "Right", False
12753             PickReference "block2", "Origin", True
12754             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12756         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12757         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12759     Remember "3", feature
12760     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
12761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12763     doc.ClearSelection2 True
12764     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12766     doc.ClearSelection2 True
12767     PickReference "block", "Top", False
12768     PickReference "block2", "Origin", True
12769     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12770     If feature Is Nothing Then
12771         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12773         doc.ClearSelection2 True
12774         PickReference "block", "Top", False
12775         PickReference "block2", "Origin", True
12776         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12777         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12779     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12780     If PoseError("block2") > 0.00001 Then
12781         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12783         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12785         doc.ClearSelection2 True
12786         PickReference "block", "Top", False
12787         PickReference "block2", "Origin", True
12788         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12789         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12791             doc.ClearSelection2 True
12792             PickReference "block", "Top", False
12793             PickReference "block2", "Origin", True
12794             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12796         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12797         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12799     Remember "4", feature
12800     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12803     doc.ClearSelection2 True
12804     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12806     doc.ClearSelection2 True
12807     PickReference "block2", "Right", False
12808     PickReference "block", "Right", True
12809     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12810     If feature Is Nothing Then
12811         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12813         doc.ClearSelection2 True
12814         PickReference "block2", "Right", False
12815         PickReference "block", "Right", True
12816         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12817         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12819     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12820     Remember "5", feature
End Sub

Private Sub Build119()
    Dim feature As Object
    Dim transform As Variant
12826     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12829     doc.ClearSelection2 True
12830     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12831     Set feature = InsertComponent("P01a", "block", transform, True)
12832     Remember "0", feature
12833     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, -20, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12836     doc.ClearSelection2 True
12837     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.02#, -0.02#, 0.01#, 1, 0, 0, 0)
12838     Set feature = InsertComponent("P01a", "block2", transform, False)
12839     Remember "1", feature
12840     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12843     doc.ClearSelection2 True
12844     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12846     doc.ClearSelection2 True
12847     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12848     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12849     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12850     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
12851     Remember "2", feature
12852     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
12853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12855     doc.ClearSelection2 True
12856     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12858     doc.ClearSelection2 True
12859     PickReference "block", "Right", False
12860     PickReference "block2", "Origin", True
12861     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12862     If feature Is Nothing Then
12863         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12865         doc.ClearSelection2 True
12866         PickReference "block", "Right", False
12867         PickReference "block2", "Origin", True
12868         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12869         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12871     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
12872     If PoseError("block2") > 0.00001 Then
12873         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12875         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12877         doc.ClearSelection2 True
12878         PickReference "block", "Right", False
12879         PickReference "block2", "Origin", True
12880         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12881         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12883             doc.ClearSelection2 True
12884             PickReference "block", "Right", False
12885             PickReference "block2", "Origin", True
12886             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12888         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
12889         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12891     Remember "3", feature
12892     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": -20}, ""kind"": ""assembly""}"
12893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12895     doc.ClearSelection2 True
12896     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12898     doc.ClearSelection2 True
12899     PickReference "block", "Top", False
12900     PickReference "block2", "Origin", True
12901     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12902     If feature Is Nothing Then
12903         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12905         doc.ClearSelection2 True
12906         PickReference "block", "Top", False
12907         PickReference "block2", "Origin", True
12908         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12909         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12911     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
12912     If PoseError("block2") > 0.00001 Then
12913         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12915         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12917         doc.ClearSelection2 True
12918         PickReference "block", "Top", False
12919         PickReference "block2", "Origin", True
12920         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12921         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12923             doc.ClearSelection2 True
12924             PickReference "block", "Top", False
12925             PickReference "block2", "Origin", True
12926             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12928         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
12929         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12931     Remember "4", feature
12932     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12935     doc.ClearSelection2 True
12936     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12938     doc.ClearSelection2 True
12939     PickReference "block2", "Right", False
12940     PickReference "block", "Right", True
12941     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
12942     If feature Is Nothing Then
12943         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12945         doc.ClearSelection2 True
12946         PickReference "block2", "Right", False
12947         PickReference "block", "Right", True
12948         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12949         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12951     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
12952     Remember "5", feature
End Sub

Private Sub Build120()
    Dim feature As Object
    Dim transform As Variant
12958     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12961     doc.ClearSelection2 True
12962     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12963     Set feature = InsertComponent("P01a", "block", transform, True)
12964     Remember "0", feature
12965     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12968     doc.ClearSelection2 True
12969     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12970     Set feature = InsertComponent("P16a", "pin", transform, False)
12971     Remember "1", feature
12972     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12975     doc.ClearSelection2 True
12976     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12978     doc.ClearSelection2 True
12979     PickReference "pin", "Origin", False
12980     PickReference "", "Origin", True
12981     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12982     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
12983     Remember "2", feature
End Sub

Private Sub Build121()
    Dim feature As Object
    Dim transform As Variant
12989     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12992     doc.ClearSelection2 True
12993     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
12994     Set feature = InsertComponent("P01a", "block", transform, True)
12995     Remember "0", feature
12996     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""X"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12999     doc.ClearSelection2 True
13000     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13001     Set feature = InsertComponent("P16a", "pin", transform, False)
13002     Remember "1", feature
13003     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13006     doc.ClearSelection2 True
13007     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13009     doc.ClearSelection2 True
13010     PickReference "pin", "Origin", False
13011     PickReference "", "Origin", True
13012     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13013     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13014     Remember "2", feature
End Sub

Private Sub Build122()
    Dim feature As Object
    Dim transform As Variant
13020     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13023     doc.ClearSelection2 True
13024     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
13025     Set feature = InsertComponent("P01a", "block", transform, True)
13026     Remember "0", feature
13027     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""Y"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13030     doc.ClearSelection2 True
13031     transform = Array(0.707106781187#, 0.0#, -0.707106781187#, 0.0#, 1.0#, 0.0#, 0.707106781187#, 0.0#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13032     Set feature = InsertComponent("P16a", "pin", transform, False)
13033     Remember "1", feature
13034     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13037     doc.ClearSelection2 True
13038     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13040     doc.ClearSelection2 True
13041     PickReference "pin", "Origin", False
13042     PickReference "", "Origin", True
13043     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13044     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13045     Remember "2", feature
13046     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""plane"": ""Front""}, ""b"": {""plane"": ""Front""}, ""joint"": ""ball"", ""max"": 45, ""min"": 0, ""moving"": ""pin"", ""name"": ""pin-ball-2"", ""type"": ""limit_angle"", ""value"": 45}, ""kind"": ""assembly""}"
13047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13049     doc.ClearSelection2 True
13050     callInputs = "mate pin-ball-2 limit_angle a={""component"": ""pin"", ""plane"": ""Front""} b={""plane"": ""Front""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13052     doc.ClearSelection2 True
13053     PickReference "pin", "Front", False
13054     PickReference "", "Front", True
13055     Set feature = TryMate("pin-ball-2", 0, "limits 0..0.785398", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.0#, False, False, 0)
13056     If feature Is Nothing Then
13057         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13059         doc.ClearSelection2 True
13060         PickReference "pin", "Front", False
13061         PickReference "", "Front", True
13062         Set feature = TryMate("pin-ball-2", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
13063         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13065     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-2 (see the option lines of the log)"
13066     Remember "3", feature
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

End Sub

Private Sub Build135()

End Sub

Private Sub Build136()
    Dim feature As Object
    Dim transform As Variant
13124     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13127     doc.ClearSelection2 True
13128     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13129     Set feature = InsertComponent("P01a", "block", transform, True)
13130     Remember "0", feature
13131     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13134     doc.ClearSelection2 True
13135     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13136     Set feature = InsertComponent("P16a", "pin", transform, False)
13137     Remember "1", feature
13138     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13141     doc.ClearSelection2 True
13142     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13143     Set feature = InsertComponent("P02a", "ring", transform, True)
13144     Remember "2", feature
13145     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13148     doc.ClearSelection2 True
13149     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13151     doc.ClearSelection2 True
13152     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13153     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13154     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13155     Remember "3", feature
End Sub

Private Sub Build137()
    Dim feature As Object
    Dim transform As Variant
13161     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13164     doc.ClearSelection2 True
13165     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13166     Set feature = InsertComponent("P01a", "block", transform, True)
13167     Remember "0", feature
13168     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13171     doc.ClearSelection2 True
13172     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13173     Set feature = InsertComponent("P16a", "pin", transform, False)
13174     Remember "1", feature
13175     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13178     doc.ClearSelection2 True
13179     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13180     Set feature = InsertComponent("P02a", "ring", transform, True)
13181     Remember "2", feature
13182     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13185     doc.ClearSelection2 True
13186     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13188     doc.ClearSelection2 True
13189     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13190     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13191     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13192     Remember "3", feature
13193     apiInputs = "op=4 inputs(mm)={""component"": ""pin"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
13194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13196     doc.ClearSelection2 True
13197     Set feature = components("pin")
    stepLabel = currentIdentity & ": SetSuppression2"
13199     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
13200     Remember "4", feature
End Sub

Private Sub Build138()
    Dim feature As Object
    Dim transform As Variant
13206     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13209     doc.ClearSelection2 True
13210     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13211     Set feature = InsertComponent("P01a", "block", transform, True)
13212     Remember "0", feature
13213     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13216     doc.ClearSelection2 True
13217     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13218     Set feature = InsertComponent("P16a", "pin", transform, False)
13219     Remember "1", feature
13220     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13223     doc.ClearSelection2 True
13224     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13225     Set feature = InsertComponent("P02a", "ring", transform, True)
13226     Remember "2", feature
13227     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13230     doc.ClearSelection2 True
13231     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13233     doc.ClearSelection2 True
13234     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13235     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13236     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13237     Remember "3", feature
13238     apiInputs = "op=4 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
13239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13241     doc.ClearSelection2 True
13242     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
13244     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
13245     Remember "4", feature
End Sub

Private Sub Build139()
    Dim feature As Object
    Dim transform As Variant
13251     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13254     doc.ClearSelection2 True
13255     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13256     Set feature = InsertComponent("P01a", "block", transform, True)
13257     Remember "0", feature
13258     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13261     doc.ClearSelection2 True
13262     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13263     Set feature = InsertComponent("P16a", "pin", transform, False)
13264     Remember "1", feature
13265     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13268     doc.ClearSelection2 True
13269     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
13270     Set feature = InsertComponent("P02a", "ring", transform, True)
13271     Remember "2", feature
13272     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13275     doc.ClearSelection2 True
13276     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13278     doc.ClearSelection2 True
13279     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13280     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13281     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
13282     RememberMate "pin_top"
13283     Remember "3", feature
13284     apiInputs = "op=4 inputs(mm)={""kind"": ""assembly"", ""mate"": ""pin_top"", ""suppressed"": true, ""type"": ""assembly""}"
13285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13287     doc.ClearSelection2 True
13288     SuppressMate "pin_top"
13289     Set feature = mateFeatures("pin_top")
13290     Remember "4", feature
End Sub

Private Sub Build140()

End Sub

Private Sub Build141()

End Sub

Private Sub Build142()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13305     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13308     doc.ClearSelection2 True
13309     StartSketch "XZ", Nothing, 0.0#
13310     p = LocalPoint(0.0#, 0.0#, 0.0#)
13311     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13312     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13314     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13315     EndEntity
13316     Require segment, "Sketch entity creation failed"
13317     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13321     doc.SketchManager.InsertSketch True
13322     Set feature = NewestFeature()
13323     Remember "axis_circle", feature
13324     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13327     doc.ClearSelection2 True
13328     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13329     Remember "curve", feature
13330     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13333     doc.ClearSelection2 True
13334     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13335     Remember "profile_plane", feature
13336     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13339     doc.ClearSelection2 True
13340     StartSketchOnFeature Ref("profile_plane")
13341     VerifyProfilePlane
13342     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13343     ProfileCentre p
13344     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13345     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13347     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13348     EndEntity
13349     Require segment, "Sketch entity creation failed"
13350     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13351     PierceCircle segment, Ref("curve")
13352     profileCircleRadius = 0.001#
13353     DiagCircleCentre segment
13354     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13356     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13358     doc.SketchManager.InsertSketch True
13359     Set feature = NewestFeature()
13360     Remember "profile", feature
13361     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13364     doc.ClearSelection2 True
13365     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13366     Remember "4", feature
End Sub

Private Sub Build143()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13373     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13376     doc.ClearSelection2 True
13377     StartSketch "XZ", Nothing, 0.0#
13378     p = LocalPoint(0.0#, 0.0#, 0.0#)
13379     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13380     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13382     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13383     EndEntity
13384     Require segment, "Sketch entity creation failed"
13385     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13387     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13389     doc.SketchManager.InsertSketch True
13390     Set feature = NewestFeature()
13391     Remember "axis_circle", feature
13392     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13395     doc.ClearSelection2 True
13396     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13397     Remember "curve", feature
13398     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13401     doc.ClearSelection2 True
13402     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13403     Remember "profile_plane", feature
13404     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13407     doc.ClearSelection2 True
13408     StartSketchOnFeature Ref("profile_plane")
13409     VerifyProfilePlane
13410     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13411     ProfileCentre p
13412     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13413     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13415     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13416     EndEntity
13417     Require segment, "Sketch entity creation failed"
13418     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13419     PierceCircle segment, Ref("curve")
13420     profileCircleRadius = 0.001#
13421     DiagCircleCentre segment
13422     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13426     doc.SketchManager.InsertSketch True
13427     Set feature = NewestFeature()
13428     Remember "profile", feature
13429     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13432     doc.ClearSelection2 True
13433     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13434     Remember "4", feature
End Sub

Private Sub Build144()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13441     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13444     doc.ClearSelection2 True
13445     StartSketch "XZ", Nothing, 0.0#
13446     p = LocalPoint(0.0#, 0.0#, 0.0#)
13447     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13448     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13450     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13451     EndEntity
13452     Require segment, "Sketch entity creation failed"
13453     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13455     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13457     doc.SketchManager.InsertSketch True
13458     Set feature = NewestFeature()
13459     Remember "axis_circle", feature
13460     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13463     doc.ClearSelection2 True
13464     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13465     Remember "curve", feature
13466     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13469     doc.ClearSelection2 True
13470     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13471     Remember "profile_plane", feature
13472     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13475     doc.ClearSelection2 True
13476     StartSketchOnFeature Ref("profile_plane")
13477     VerifyProfilePlane
13478     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13479     ProfileCentre p
13480     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13481     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13483     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13484     EndEntity
13485     Require segment, "Sketch entity creation failed"
13486     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13487     PierceCircle segment, Ref("curve")
13488     profileCircleRadius = 0.001#
13489     DiagCircleCentre segment
13490     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13492     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13494     doc.SketchManager.InsertSketch True
13495     Set feature = NewestFeature()
13496     Remember "profile", feature
13497     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13500     doc.ClearSelection2 True
13501     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13502     Remember "4", feature
End Sub

Private Sub Build145()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13509     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13512     doc.ClearSelection2 True
13513     StartSketch "XZ", Nothing, 0.0#
13514     p = LocalPoint(0.0#, 0.0#, 0.0#)
13515     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13516     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13518     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13519     EndEntity
13520     Require segment, "Sketch entity creation failed"
13521     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13523     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13525     doc.SketchManager.InsertSketch True
13526     Set feature = NewestFeature()
13527     Remember "axis_circle", feature
13528     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13531     doc.ClearSelection2 True
13532     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13533     Remember "curve", feature
13534     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13537     doc.ClearSelection2 True
13538     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13539     Remember "profile_plane", feature
13540     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13543     doc.ClearSelection2 True
13544     StartSketchOnFeature Ref("profile_plane")
13545     VerifyProfilePlane
13546     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13547     ProfileCentre p
13548     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13549     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13551     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13552     EndEntity
13553     Require segment, "Sketch entity creation failed"
13554     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13555     PierceCircle segment, Ref("curve")
13556     profileCircleRadius = 0.001#
13557     DiagCircleCentre segment
13558     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13560     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13562     doc.SketchManager.InsertSketch True
13563     Set feature = NewestFeature()
13564     Remember "profile", feature
13565     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13568     doc.ClearSelection2 True
13569     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13570     Remember "4", feature
End Sub

Private Sub Build146()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13577     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13580     doc.ClearSelection2 True
13581     StartSketch "XZ", Nothing, 0.0#
13582     p = LocalPoint(0.0#, 0.0#, 0.0#)
13583     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13584     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13586     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13587     EndEntity
13588     Require segment, "Sketch entity creation failed"
13589     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13593     doc.SketchManager.InsertSketch True
13594     Set feature = NewestFeature()
13595     Remember "axis_circle", feature
13596     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13599     doc.ClearSelection2 True
13600     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13601     Remember "curve", feature
13602     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13605     doc.ClearSelection2 True
13606     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13607     Remember "profile_plane", feature
13608     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13611     doc.ClearSelection2 True
13612     StartSketchOnFeature Ref("profile_plane")
13613     VerifyProfilePlane
13614     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13615     ProfileCentre p
13616     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13617     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13619     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13620     EndEntity
13621     Require segment, "Sketch entity creation failed"
13622     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13623     PierceCircle segment, Ref("curve")
13624     profileCircleRadius = 0.001#
13625     DiagCircleCentre segment
13626     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13628     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13630     doc.SketchManager.InsertSketch True
13631     Set feature = NewestFeature()
13632     Remember "profile", feature
13633     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13636     doc.ClearSelection2 True
13637     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13638     Remember "4", feature
End Sub

Private Sub Build147()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13645     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13648     doc.ClearSelection2 True
13649     StartSketch "XZ", Nothing, 0.0#
13650     p = LocalPoint(0.0#, 0.0#, 0.0#)
13651     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13652     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13654     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13655     EndEntity
13656     Require segment, "Sketch entity creation failed"
13657     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13661     doc.SketchManager.InsertSketch True
13662     Set feature = NewestFeature()
13663     Remember "axis_circle", feature
13664     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13667     doc.ClearSelection2 True
13668     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
13669     Remember "curve", feature
13670     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13673     doc.ClearSelection2 True
13674     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13675     Remember "profile_plane", feature
13676     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13679     doc.ClearSelection2 True
13680     StartSketchOnFeature Ref("profile_plane")
13681     VerifyProfilePlane
13682     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13683     ProfileCentre p
13684     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13685     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13687     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13688     EndEntity
13689     Require segment, "Sketch entity creation failed"
13690     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13691     PierceCircle segment, Ref("curve")
13692     profileCircleRadius = 0.001#
13693     DiagCircleCentre segment
13694     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13696     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13698     doc.SketchManager.InsertSketch True
13699     Set feature = NewestFeature()
13700     Remember "profile", feature
13701     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13704     doc.ClearSelection2 True
13705     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13706     Remember "4", feature
End Sub

Private Sub Build148()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13713     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13714     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13716     doc.ClearSelection2 True
13717     StartSketch "XZ", Nothing, 0.0#
13718     p = LocalPoint(0.0#, 0.0#, 0.0#)
13719     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13720     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13722     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13723     EndEntity
13724     Require segment, "Sketch entity creation failed"
13725     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13727     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13729     doc.SketchManager.InsertSketch True
13730     Set feature = NewestFeature()
13731     Remember "axis_circle", feature
13732     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
13733     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13735     doc.ClearSelection2 True
13736     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
13737     Remember "curve", feature
13738     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13741     doc.ClearSelection2 True
13742     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13743     Remember "profile_plane", feature
13744     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13747     doc.ClearSelection2 True
13748     StartSketchOnFeature Ref("profile_plane")
13749     VerifyProfilePlane
13750     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13751     ProfileCentre p
13752     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13753     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13755     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13756     EndEntity
13757     Require segment, "Sketch entity creation failed"
13758     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13759     PierceCircle segment, Ref("curve")
13760     profileCircleRadius = 0.001#
13761     DiagCircleCentre segment
13762     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13764     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13766     doc.SketchManager.InsertSketch True
13767     Set feature = NewestFeature()
13768     Remember "profile", feature
13769     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13772     doc.ClearSelection2 True
13773     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13774     Remember "4", feature
End Sub

Private Sub Build149()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
13781     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13784     doc.ClearSelection2 True
13785     StartSketch "XZ", Nothing, 0.0#
13786     p = LocalPoint(0.0#, 0.0#, 0.0#)
13787     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
13788     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13790     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
13791     EndEntity
13792     Require segment, "Sketch entity creation failed"
13793     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13795     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13797     doc.SketchManager.InsertSketch True
13798     Set feature = NewestFeature()
13799     Remember "axis_circle", feature
13800     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
13801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13803     doc.ClearSelection2 True
13804     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
13805     Remember "curve", feature
13806     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
13807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13809     doc.ClearSelection2 True
13810     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
13811     Remember "profile_plane", feature
13812     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
13813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13815     doc.ClearSelection2 True
13816     StartSketchOnFeature Ref("profile_plane")
13817     VerifyProfilePlane
13818     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
13819     ProfileCentre p
13820     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
13821     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
13823     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
13824     EndEntity
13825     Require segment, "Sketch entity creation failed"
13826     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
13827     PierceCircle segment, Ref("curve")
13828     profileCircleRadius = 0.001#
13829     DiagCircleCentre segment
13830     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
13832     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13834     doc.SketchManager.InsertSketch True
13835     Set feature = NewestFeature()
13836     Remember "profile", feature
13837     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
13838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13840     doc.ClearSelection2 True
13841     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
13842     Remember "4", feature
End Sub

Private Sub Build150()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
13851     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
13852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13854     doc.ClearSelection2 True
13855     StartSketch "XZ", Nothing, 0.0#
13856     p = LocalPoint(0.0#, 0.0#, 0.0#)
13857     q = LocalPoint(0.04#, 0.0#, 0.0#)
13858     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13859     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13861     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13862     EndEntity
13863     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13865     segment.ConstructionGeometry = False
13866     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13867     p = LocalPoint(0.04#, 0.0#, 0.0#)
13868     q = LocalPoint(0.04#, 0.0#, 0.005#)
13869     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13870     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13872     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13873     EndEntity
13874     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13876     segment.ConstructionGeometry = False
13877     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13878     p = LocalPoint(0.04#, 0.0#, 0.005#)
13879     q = LocalPoint(0.005#, 0.0#, 0.005#)
13880     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13881     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13883     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13884     EndEntity
13885     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13887     segment.ConstructionGeometry = False
13888     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13889     p = LocalPoint(0.005#, 0.0#, 0.005#)
13890     q = LocalPoint(0.005#, 0.0#, 0.03#)
13891     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13892     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13894     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13895     EndEntity
13896     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13898     segment.ConstructionGeometry = False
13899     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13900     p = LocalPoint(0.005#, 0.0#, 0.03#)
13901     q = LocalPoint(0.0#, 0.0#, 0.03#)
13902     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13903     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13905     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13906     EndEntity
13907     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13909     segment.ConstructionGeometry = False
13910     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
13911     p = LocalPoint(0.0#, 0.0#, 0.03#)
13912     q = LocalPoint(0.0#, 0.0#, 0.0#)
13913     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
13914     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
13916     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
13917     EndEntity
13918     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
13920     segment.ConstructionGeometry = False
13921     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
13923     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
13925     doc.SketchManager.InsertSketch True
13926     Set feature = NewestFeature()
13927     Remember "0", feature
13928     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
13929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13931     doc.ClearSelection2 True
13932     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
13934     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
13936     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
13937     Remember "1", feature
13938     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
13939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13941     doc.ClearSelection2 True
13942     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
13943     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
13945     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
13946     Remember "2", feature
End Sub

Private Sub Build151()
    Dim feature As Object
13951     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
13952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13954     doc.ClearSelection2 True
13955     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
13956     Set feature = doc
13957     Remember "0", feature
End Sub
