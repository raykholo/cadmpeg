Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.24.3 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.24.3"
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
Private Const swComponentRigidSolving As Long = 0
Private Const swComponentFlexibleSolving As Long = 1
Private Const swComponentFullyResolved As Long = 2
Private Const swSetValue_InThisConfiguration As Long = 1
Private Const swSetValue_InSpecificConfigurations As Long = 3
Private Const swMirrorNameSuffix As Long = 1
Private Const swMirrorNameCustom As Long = 2
Private Const swFmLocalLPattern As Long = 108
Private Const swFmLocalCirPattern As Long = 109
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
Private configOfLabel As Object
Private partFiles As Object
Private patternInstances As Object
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
195     On Error GoTo Fatal
196     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
198     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
200     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
202     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
203         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
204             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
206             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
210     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
211     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
213     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
215     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
216     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
218     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
220     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
221     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
223     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
225     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
226     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
228     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
230     revision = app.RevisionNumber()
231     pieces = Split(revision, ".")
232     swMajor = CLng(pieces(0))
233     version = CStr(CLng(pieces(0)) + 1992)
234     build = "0"
235     If UBound(pieces) > 0 Then
236         build = pieces(1)
237         For i = 2 To UBound(pieces)
238             build = build & "-" & pieces(i)
        Next i
    End If
241     target = OUTPUT_FOLDER
242     Set fs = CreateObject("Scripting.FileSystemObject")
243     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
246         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
248         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
251     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
253     folder = fs.BuildPath(target, root)
254     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
256     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
257         attempt = attempt + 1
258         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
260         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
263     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
265     oldStep = app.GetUserPreferenceIntegerValue(78)
266     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
268     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
269     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
271     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
272     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
273     Set skipBuilt = CreateObject("Scripting.Dictionary")
274     runBuild = build
275     runVersion = version
276     ScanCrashes target, root, folder, version, build
277     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
278         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
280         FindBuilt target, root, version, build
281         ResolveSkips folder
    End If
283     For i = 0 To 152 - 1
    stepLabel = currentIdentity & ": Exists"
285         If skipBuilt.Exists(DesignId(i)) Then
286             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
288             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
291     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
293     Set shellApp = CreateObject("WScript.Shell")
294     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
298     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
299     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
300     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
302     AppendLog folder, "setup", "finish", 0, 0, finishText
303     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
304     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
307     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
308     On Error Resume Next
309     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
310     Resume Cleanup
Cleanup:
312     On Error Resume Next
313     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
315     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
316     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
317     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
319     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
320     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
321     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
323     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
324     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
325     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
327     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
328     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
329     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
331     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
332     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
333     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
334     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
336     If Len(finalMessage) > 0 Then
337         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
341         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
342         Err.Clear
343         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
348     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
353     noun = "recipes"
354     If total = 1 Then noun = "recipe"
355     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
356     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
366     On Error GoTo Failed
367     Set doc = Nothing
368     Set loadedDocs = Nothing
369     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
370     attemptErrorsSaved = False
371     started = Timer
372     identity = DesignId(index)
373     currentIdentity = identity
374     Set mitigations = CreateObject("Scripting.Dictionary")
375     Set primaryFailures = CreateObject("Scripting.Dictionary")
376     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
377     matrixLogged = False
378     drivenCount = 0
379     Set widthDimension = Nothing
380     apiInputs = "": callInputs = ""
381     stepLabel = identity & ": preflight"
382     status = "failed"
383     files = "[]"
384     currentFolder = folder
385     message = Unsupported(index)
386     If Len(message) = 0 Then message = MissingDependency(index, folder)
387     If Len(message) = 0 Then message = VersionGate(index, major)
388     If major < 26 Then message = "needs SolidWorks 2018+"
389     If Len(message) > 0 Then
390         status = "not_scripted"
391         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
394     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
395         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
396         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
397         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
399         AttemptDesign index, folder, True
400         ClearMarker folder
401         status = "ok"
402         files = attemptFiles
    Else
404         RunProbes index, folder, started, status, message, files
    End If
406     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
409     ClearMarker folder
410     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
411     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
412     status = "failed"
413     files = "[]"
414     Resume Finished
Finished:
416     On Error GoTo ReportFailed
417     priorRows = resultRows
418     If Len(priorRows) > 0 Then priorRows = priorRows & ","
419     GoSub PersistRow
420     On Error GoTo CleanupFailed
421     EndEntity
422     If status <> "ok" Then
423         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
425         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
427         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
429         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
431         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
433         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
435     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
437         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
439         app.CloseDoc doc.GetTitle()
    End If
441     Set doc = Nothing
442     If Not loadedDocs Is Nothing Then
443         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
445             app.CloseDoc CStr(title)
        Next title
    End If
448     Set loadedDocs = Nothing
449     On Error GoTo ReportFailed
450     GoSub PersistRow
451     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
452     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
455     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
456     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
457     status = "failed"
458     files = "[]"
459     GoSub PersistRow
460     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
463     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
465     elapsed = Timer - started
466     If elapsed < 0 Then elapsed = elapsed + 86400#
467     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
471     If status = "ok" And Len(placementReport) > 0 Then resultRow = resultRow & ",""placements"":" & Quote(placementReport)
472     If CandidateCount(index) > 0 And status <> "not_scripted" Then
473         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
475     resultRow = resultRow & "}"
476     resultRows = priorRows & resultRow
477     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
478     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
483     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
485     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
487     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
489     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
491     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
493     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
495     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
501     i = 1
502     Do While i <= Len(row)
503         c = Mid$(row, i, 1)
504         If c = "{" Then
505             depth = depth + 1
        ElseIf c = "}" Then
507             depth = depth - 1
        ElseIf c = Chr$(34) Then
509             token = ""
510             i = i + 1
511             Do While i <= Len(row)
512                 c = Mid$(row, i, 1)
513                 If c = "\" Then
514                     i = i + 1
515                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
517                     Exit Do
                Else
519                     token = token & c
                End If
521                 i = i + 1
            Loop
523             j = i + 1
524             Do While j <= Len(row) And Mid$(row, j, 1) = " "
525                 j = j + 1
            Loop
527             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
528             If isKey And token = key Then
529                 j = j + 1
530                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
531                     j = j + 1
                Loop
533                 If Mid$(row, j, 1) = Chr$(34) Then
534                     j = j + 1
535                     Do While j <= Len(row)
536                         c = Mid$(row, j, 1)
537                         If c = "\" Then
538                             j = j + 1
539                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
541                             Exit Do
                        Else
543                             JsonRowValue = JsonRowValue & c
                        End If
545                         j = j + 1
                    Loop
                End If
548                 Exit Function
            End If
        End If
551         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
559     Set fs = CreateObject("Scripting.FileSystemObject")
560     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
562     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
564         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
566             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
567                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
569                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
570                 depth = 0: inString = False
571                 For i = 1 To Len(text)
572                     c = Mid$(text, i, 1)
573                     If inString Then
574                         If c = "\" Then
575                             i = i + 1
                        ElseIf c = Chr$(34) Then
577                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
580                         inString = True
                    ElseIf c = "{" Then
582                         depth = depth + 1
583                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
585                         depth = depth - 1
586                         If depth = 0 Then
587                             row = Mid$(text, start, i - start + 1)
588                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
590                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
597     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
604     shown = IIf(Len(candidate) > 0, candidate, "-")
605     channel = FreeFile
606     Open folder & "\inprogress.txt" For Output As #channel
607     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
608     Close #channel
609     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
614     On Error Resume Next
615     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
617     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
618     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
627     Set crashedUnits = CreateObject("Scripting.Dictionary")
628     Set fs = CreateObject("Scripting.FileSystemObject")
629     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
631     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
633         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
635             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
637             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
638             found = False
    stepLabel = currentIdentity & ": FileExists"
640             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
642                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
644                 fs.MoveFile markerPath, knownPath
645                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
647                 fresh = False: found = True
            End If
649             If found Then
650                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
651                 channel = FreeFile
652                 Open knownPath For Input As #channel
653                 Do While Not EOF(channel)
654                     Line Input #channel, textLine
655                     fields = Split(textLine, vbTab)
656                     If UBound(fields) >= 1 Then
657                         sameBuild = True
658                         If UBound(fields) >= 3 Then
659                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
661                         If UBound(fields) >= 4 Then
662                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
665                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
666                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
668                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
669                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
671                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
675                 Close #channel
            End If
        End If
    Next sub1
679     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
685     For i = 0 To 152 - 1
    stepLabel = currentIdentity & ": Exists"
687         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
689     If found = 0 Then
690         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
691         Exit Sub
    End If
693     Do
694         changed = False
695         For i = 0 To 152 - 1
    stepLabel = currentIdentity & ": Exists"
697             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
698                 parts = Split(DependencyIds(i), ",")
699                 For k = 0 To UBound(parts)
700                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
702                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
704                         skipBuilt.Remove dependency
705                         rebuilt = rebuilt & " " & dependency
706                         found = found - 1
707                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
713     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
714     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
718     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
723     currentIdentity = identity
724     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
726     If Len(resultRows) > 0 Then resultRows = resultRows & ","
727     resultRows = resultRows & row
728     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
729     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
734     needle = """status"":" & Quote(status) & ",""error"""
735     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
743     identity = currentIdentity
744     BeginUnit folder, identity, probeCandidate
745     matrixLogged = False
746     drivenCount = 0
747     Set widthDimension = Nothing
748     probeNote = ""
749     Set refs = CreateObject("Scripting.Dictionary")
750     Set components = CreateObject("Scripting.Dictionary")
751     Set stateChecks = New Collection
752     Set loadedDocs = New Collection
753     ResetAssemblyState
754     Set lastFeature = Nothing
755     If IsDrawing(index) Then
756         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
758         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
760         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
761         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
762         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
764         loadedDocs.Add model.GetTitle()
    Else
766         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
769     Set doc = app.NewDocument(template, 0, 0#, 0#)
770     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
772     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
774     attemptOldErrors = doc.ShowFeatureErrorDialog
775     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
777     doc.ShowFeatureErrorDialog = False
778     BuildDesign index
779     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
781         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
783     VerifyEquations
784     If IsAssembly(index) Then PlacementChecks index
785     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
786     Set fs = CreateObject("Scripting.FileSystemObject")
787     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
788     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
789     attemptFiles = "[]"
790     If Not saveResult Then Exit Sub
791     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
793     SaveFile fs.BuildPath(folder, native)
794     If IsDrawing(index) Then
795         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
797         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
799         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
801         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
804     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
806         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
808         app.CloseDoc doc.GetTitle()
809         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
811         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
813     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & extraFiles & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
819     On Error GoTo Failed
820     helixStartKnown = False
821     helixEndKnown = False
822     AttemptDesign index, folder, saveResult
823     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
826     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
827     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
833     On Error GoTo Failed
834     If doc Is Nothing Then entityModeSaved = False
835     EndEntity
836     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
838         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
840         app.CloseDoc doc.GetTitle()
    End If
842     Set doc = Nothing
843     attemptErrorsSaved = False
844     If Not loadedDocs Is Nothing Then
845         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
847             app.CloseDoc CStr(title)
        Next title
    End If
850     Set loadedDocs = Nothing
851     Exit Sub
Failed:
853     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
854     Set doc = Nothing
855     Set loadedDocs = Nothing
856     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
861     Set fs = CreateObject("Scripting.FileSystemObject")
862     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
864         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
870     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
871     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
872     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
881     count = CandidateCount(index)
882     probesJson = ""
883     probeKept = ""
884     status = "failed"
885     For k = 1 To count
886         itemName = CandidateName(index, k)
887         elapsed = Timer - started
888         If elapsed < 0 Then elapsed = elapsed + 86400#
889         If kept And elapsed > PROBE_SECONDS Then
890             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
891             entry = ProbeEntry(itemName, False, failure, "")
892             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
894             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
895             entry = ProbeEntry(itemName, False, failure, "")
896             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
897             If Len(summary) > 0 Then summary = summary & " | "
898             summary = summary & itemName & ": " & failure
        Else
900             probeCandidate = itemName
901             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
903                 Set mitigations = CreateObject("Scripting.Dictionary")
904                 Set primaryFailures = CreateObject("Scripting.Dictionary")
905                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
907             failure = TryAttempt(index, folder, Not kept)
908             ReleaseAttempt folder
909             ClearMarker folder
910             probeCandidate = ""
911             If Len(failure) = 0 Then
912                 entry = ProbeEntry(itemName, True, "", probeNote)
913                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
914                 If Not kept Then
915                     kept = True
916                     probeKept = Left$(itemName, 60)
917                     files = attemptFiles
918                     Set keptMitigations = mitigations
919                     Set keptPrimary = primaryFailures
920                     Set keptFallback = fallbackSuccesses
                End If
            Else
923                 entry = ProbeEntry(itemName, False, failure, probeNote)
924                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
925                 If Len(summary) > 0 Then summary = summary & " | "
926                 summary = summary & itemName & ": " & failure
927                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
930         If k <= 20 Then
931             If Len(probesJson) > 0 Then probesJson = probesJson & ","
932             probesJson = probesJson & entry
        End If
    Next k
935     If kept Then
936         status = "ok"
937         Set mitigations = keptMitigations
938         Set primaryFailures = keptPrimary
939         Set fallbackSuccesses = keptFallback
    Else
941         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
948     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
949     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
954     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
956     TryTopologySelect = topology.Select4(appendSelection, data)
957     Exit Function
Failed:
959     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
964     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
965     mitigations(itemName) = mitigations(itemName) + 1
966     If primaryFailed Then
967         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
968         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
969         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
975     For Each itemName In mitigations.Keys
976         If Len(entries) > 0 Then entries = entries & " "
977         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
978         If primaryFailures.Exists(itemName) Then
979             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
982     If Len(entries) = 0 Then entries = "none"
983     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
988     For Each itemName In mitigations.Keys
989         If Len(entries) > 0 Then entries = entries & ","
990         counts = "{""count"":" & CStr(mitigations(itemName))
991         If primaryFailures.Exists(itemName) Then
992             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
994         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
996     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
1001     channel = FreeFile
1002     Open folder & "\FixtureBuilder.log" For Append As #channel
1003     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
1006     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1011     Set fs = CreateObject("Scripting.FileSystemObject")
1012     If Len(tried) > 0 Then tried = tried & "; "
1013     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
1015     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1022     Set fs = CreateObject("Scripting.FileSystemObject")
1023     Select Case kind
        Case "part"
1025             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1027             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1029             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1031     If Len(override) > 0 Then
1032         candidate = TryTemplate(override, tried)
1033         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1036     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1037     If Len(defaultTemplate) > 0 Then
1038         candidate = TryTemplate(defaultTemplate, tried)
1039         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1042     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
1044     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
1046     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1048     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1050     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1052     extension = fs.GetExtensionName(filename)
1053     For Each folder In Split(folders, ";")
1054         folder = Trim$(CStr(folder))
1055         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1057             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1058             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1060             match = fs.BuildPath(folder, "*." & extension)
1061             If Len(tried) > 0 Then tried = tried & "; "
1062             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1064             If fs.FolderExists(folder) Then
1065                 match = Dir$(match)
1066                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1068                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1069                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1070                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1075     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1079     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1085     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1086     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1092     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1094     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1096     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1098     Set manager = doc.Extension.CustomPropertyManager("")
1099     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1101         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1103         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1106     configs = doc.GetConfigurationNames()
1107     If Not IsEmpty(configs) Then
1108         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1110             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1111             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1113                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1115                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1123     text = Replace(text, "\", "\\")
1124     text = Replace(text, Chr$(34), "\" & Chr$(34))
1125     text = Replace(text, vbCr, "\r")
1126     text = Replace(text, vbLf, "\n")
1127     text = Replace(text, vbTab, "\t")
1128     For code = 0 To 31
1129         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1131     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1136     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1137     Set regex = CreateObject("VBScript.RegExp")
1138     regex.Global = True
1139     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1140     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1145     Set stream = CreateObject("ADODB.Stream")
1146     stream.Type = 2
1147     stream.Charset = "utf-8"
1148     stream.Open
1149     stream.WriteText text
1150     stream.Position = 0
1151     stream.Type = 1
1152     stream.Position = 3
1153     Set binaryStream = CreateObject("ADODB.Stream")
1154     binaryStream.Type = 1
1155     binaryStream.Open
1156     stream.CopyTo binaryStream
1157     binaryStream.SaveToFile path, 2
1158     binaryStream.Close
1159     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1163     If itemName = "last" Then
1164         Set Ref = lastFeature
    Else
1166         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1171     Require feature, "Feature API returned no feature"
1172     Set lastFeature = feature
1173     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1175     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1179     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1183     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1189     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1191     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1193     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1196     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1198     If TypeOf entity Is SldWorks.SketchSegment Then
1199         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1201         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1203         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1207         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1208         selected = TryTopologySelect(topology, appendSelection, data)
1209         afterSelect = before
1210         If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1212             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1213             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1214             If Select4Grew(appendSelection, before, afterSelect) Then
1215                 RecordMitigation "select4-false-but-selected", True
1216                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1217                 selected = True
            End If
        End If
1220         If Not selected Then
1221             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1223             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1224                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1226             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1234     If appendSelection Then
1235         Select4Grew = (after = before + 1)
    Else
1237         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1246     If Not appendSelection Then Exit Function
1247     RecordMitigation "multiselect2-append-count", True
1248     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1249     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1250     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1251     If after <> before + 1 Then Exit Function
1252     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1253     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1259     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1260     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1261     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1262     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1269     callInputs = kind & " point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    stepLabel = currentIdentity & ": GetBodies2"
1271     bodies = PartDocument(doc).GetBodies2(0, False)
1272     If Not IsEmpty(bodies) Then
1273         For Each body In bodies
1274             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1276                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1279                 entities = body.GetEdges()
            End If
1281             If Not IsEmpty(entities) Then
1282                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1284                     closeFlag = entity.GetClosestPointOn(x, y, z)
1285                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1286                     matches = False
1287                     If distance <= 0.0000001 ^ 2 Then
1288                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1290                             normal = entity.Normal
1291                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1294                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1296                             tangent = curve.Evaluate2(closeFlag(3), 1)
1297                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1298                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1301                     If matches Then
1302                         count = count + 1
1303                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1309     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1315     doc.ClearSelection2 True
1316     If Not face Is Nothing Then
1317         sketchPlane = "face"
1318         Pick face, False, 0
    Else
1320         sketchPlane = plane
1321         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1323         Set feature = doc.FirstFeature()
1324         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1326             If feature.GetTypeName2() = "RefPlane" Then
1327                 If count = wanted Then Exit Do
1328                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1331             Set feature = feature.GetNextFeature()
        Loop
1333         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1335         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1336         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1338             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1339             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1341             doc.ClearSelection2 True
1342             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1344             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1348     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1350     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean, Optional ByVal config As String = "") As Object
    ' recipe is the part's file name (a copy made for the recipe, A23c and A26, has its own); config the configuration it references.
1355     Set InsertComponent = InsertFile(recipe, ".sldprt", itemName, transform, grounded, config)
1356     partFiles(itemName) = recipe
1357     If Len(config) > 0 Then ReferenceConfiguration itemName, config
End Function

Private Function InsertSubassembly(ByVal file As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    ' A subassembly saved earlier in this run (BeginSubassembly .. EndSubassembly) goes in like a part, from its own .sldasm file.
1362     Set InsertSubassembly = InsertFile(file, ".sldasm", itemName, transform, grounded)
1363     fileOfLabel(currentScope & "|" & itemName) = file
End Function

Private Function InsertFile(ByVal recipe As String, ByVal extension As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean, Optional ByVal config As String = "") As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long, documentType As Long
1368     path = currentFolder & "\" & recipe & extension
1369     documentType = swDocPART
1370     If extension = ".sldasm" Then documentType = swDocASSEMBLY
    stepLabel = currentIdentity & ": OpenDoc6"
1372     Set model = app.OpenDoc6(path, documentType, 1, "", errors, warnings)
1373     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1374     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1376     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1378     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1379     Require active, "Assembly activation failed"
1380     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1382     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, config, 0#, 0#, 0#)
1383     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1385     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1386     Set components(itemName) = component
1387     poses(currentScope & "|" & itemName) = transform
1388     Ground component, grounded
1389     Set InsertFile = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1394     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1396     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1397     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1399         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1402         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Sub ResetAssemblyState()
    ' Round 19 (A11 and up): what one assembly recipe remembers about its components, subassembly files, mates and read-back.
1408     Set poses = CreateObject("Scripting.Dictionary")
1409     Set fileOfLabel = CreateObject("Scripting.Dictionary")
1410     Set localNames = CreateObject("Scripting.Dictionary")
1411     Set mateFeatures = CreateObject("Scripting.Dictionary")
1412     Set configOfLabel = CreateObject("Scripting.Dictionary")
1413     Set partFiles = CreateObject("Scripting.Dictionary")
1414     Set patternInstances = CreateObject("Scripting.Dictionary")
1415     Set subStack = New Collection
1416     currentScope = ""
1417     extraFiles = ""
1418     placementProblems = ""
1419     placementChecked = 0
1420     placementSkipped = 0
1421     placementReport = ""
End Sub

Private Sub NoteOption(ByVal text As String)
1425     AppendLog currentFolder, currentIdentity, "option", 0, 0, text
End Sub

Private Function ObjectArray1(ByVal item As Object) As Variant
    Dim values(0) As Object
1430     Set values(0) = item
1431     ObjectArray1 = values
End Function

Private Function LongArray1(ByVal item As Long) As Variant
    Dim values(0) As Long
1436     values(0) = item
1437     LongArray1 = values
End Function

Private Function StringArray1(ByVal item As String) As Variant
    Dim values(0) As String
1442     values(0) = item
1443     StringArray1 = values
End Function

Private Function FileStem(ByVal path As String) As String
    Dim position As Long
1448     position = InStrRev(path, "\")
1449     If InStrRev(path, "/") > position Then position = InStrRev(path, "/")
1450     path = Mid$(path, position + 1)
1451     If InStrRev(path, ".") > 0 Then path = Left$(path, InStrRev(path, ".") - 1)
1452     FileStem = path
End Function

Private Sub SaveModel(ByVal model As Object, ByVal path As String, ByVal blank As Boolean)
    ' Save a part document (a copy made for this recipe) with the same blanking and SaveAs as every other file.
    Dim assemblyDoc As Object, message As String
1458     Set assemblyDoc = doc
1459     On Error GoTo Failed
1460     Set doc = model
1461     If blank Then BlankProperties
1462     SaveFile path
1463     Set doc = assemblyDoc
1464     Exit Sub
Failed:
1466     message = "(line " & CStr(Erl) & "): " & Err.Description
1467     Set doc = assemblyDoc
1468     Err.Raise 5, , message
End Sub

Private Sub ReferenceConfiguration(ByVal label As String, ByVal config As String)
    ' The configuration of a placed part: AddComponent5 was given its name; IComponent2.ReferencedConfiguration says which one the component
    ' really references. If SolidWorks ignored the argument, the property is put (component-configuration-put).
    Dim component As Object, got As String
1475     Set component = components(label)
    stepLabel = currentIdentity & ": ReferencedConfiguration"
1477     got = CStr(component.ReferencedConfiguration)
1478     If got <> config Then
1479         RecordMitigation "component-configuration-put", True, True
    stepLabel = currentIdentity & ": ReferencedConfiguration"
1481         component.ReferencedConfiguration = config
    stepLabel = currentIdentity & ": ReferencedConfiguration"
1483         got = CStr(component.ReferencedConfiguration)
1484         If got <> config Then Err.Raise 5, , "Component " & label & " references configuration " & got & " after AddComponent5 and after ReferencedConfiguration = " & config
1485         fallbackSuccesses("component-configuration-put") = fallbackSuccesses("component-configuration-put") + 1
    End If
1487     configOfLabel(label) = config
1488     NoteOption "component " & label & " references configuration " & got
End Sub

Private Sub SetSolving(ByVal component As Object, ByVal flexible As Boolean)
    ' Flexible or rigid solving of a subassembly instance: IComponent2.Solving. If the put does not stick, the same is asked of the
    ' selected component through IAssemblyDoc.CompConfigProperties5 (flexible-compconfig).
    Dim wanted As Long, got As Long
1495     wanted = swComponentRigidSolving
1496     If flexible Then wanted = swComponentFlexibleSolving
    stepLabel = currentIdentity & ": Solving"
1498     component.Solving = wanted
    stepLabel = currentIdentity & ": Solving"
1500     got = CLng(component.Solving)
1501     If got <> wanted Then
1502         RecordMitigation "flexible-compconfig", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
1504         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1506         If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
    stepLabel = currentIdentity & ": CompConfigProperties5"
1508         AssemblyDocument(doc).CompConfigProperties5 swComponentFullyResolved, wanted, swComponentVisible, False, "", False, False
    stepLabel = currentIdentity & ": Solving"
1510         got = CLng(component.Solving)
    stepLabel = currentIdentity & ": Name2"
1512         If got <> wanted Then Err.Raise 5, , "Component " & CStr(component.Name2) & ": Solving is " & CStr(got) & " after Solving = " & CStr(wanted) & " and after CompConfigProperties5 (0 rigid, 1 flexible)"
1513         fallbackSuccesses("flexible-compconfig") = fallbackSuccesses("flexible-compconfig") + 1
    End If
    stepLabel = currentIdentity & ": EditRebuild3"
1516     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild after changing the solving option failed"
    stepLabel = currentIdentity & ": Name2"
1518     NoteOption "component " & CStr(component.Name2) & " solves as " & IIf(flexible, "flexible", "rigid") & " (Solving = " & CStr(got) & ")"
End Sub

Private Function WorldPosition(ByVal path As String) As Variant
    ' The component's origin in the top assembly, mm.
    Dim component As Object, values As Variant
1524     Set component = LocateComponent(path)
    stepLabel = currentIdentity & ": GetTotalTransform"
1526     values = component.GetTotalTransform(True).ArrayData
1527     WorldPosition = Array(CDbl(values(9)) * 1000#, CDbl(values(10)) * 1000#, CDbl(values(11)) * 1000#)
End Function

Private Function SamePoint(ByVal a As Variant, ByVal b As Variant, ByVal tolerance As Double) As Boolean
    Dim i As Long
1532     SamePoint = True
1533     For i = 0 To 2
1534         If Abs(CDbl(a(i)) - CDbl(b(i))) > tolerance Then SamePoint = False
    Next i
End Function

Private Sub MoveComponent(ByVal path As String, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double)
    ' Drag a part of a flexible subassembly in the top assembly: IComponent2.SetTransformAndSolve2 with the child's transform moved by the
    ' shift (mm); if the child did not move by that much, the same transform is put on Transform2 (flexible-move-transform2).
    Dim component As Object, before As Variant, current As Variant, wanted As Variant, original As Variant, values(15) As Double, i As Long
    Dim transform As Object, solved As Boolean
1543     Set component = LocateComponent(path)
1544     before = WorldPosition(path)
    stepLabel = currentIdentity & ": ArrayData"
1546     original = component.Transform2.ArrayData
1547     For i = 0 To 15
1548         values(i) = CDbl(original(i))
    Next i
1550     values(9) = values(9) + shiftX * 0.001
1551     values(10) = values(10) + shiftY * 0.001
1552     values(11) = values(11) + shiftZ * 0.001
1553     wanted = Array(CDbl(before(0)) + shiftX, CDbl(before(1)) + shiftY, CDbl(before(2)) + shiftZ)
    stepLabel = currentIdentity & ": CreateTransform" & " " & apiInputs & " " & callInputs
1555     Set transform = app.GetMathUtility().CreateTransform(values)
1556     Require transform, "Component transform creation failed"
    stepLabel = currentIdentity & ": SetTransformAndSolve2"
1558     solved = component.SetTransformAndSolve2(transform)
1559     current = WorldPosition(path)
1560     NoteOption "move " & path & ": SetTransformAndSolve2 returned " & CStr(solved) & ", now at (" & NoteList(current) & "), wanted (" & NoteList(wanted) & ")"
1561     If Not SamePoint(current, wanted, 0.01) Then
1562         RecordMitigation "flexible-move-transform2", True, True
1563         Set component = LocateComponent(path)
    stepLabel = currentIdentity & ": Transform2"
1565         Set component.Transform2 = transform
    stepLabel = currentIdentity & ": EditRebuild3"
1567         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild after moving the component failed"
1568         current = WorldPosition(path)
1569         NoteOption "move " & path & ": Transform2 put, now at (" & NoteList(current) & ")"
1570         If Not SamePoint(current, wanted, 0.01) Then Err.Raise 5, , "The part " & path & " did not move: SetTransformAndSolve2 returned " & CStr(solved) & ", it stayed at (" & NoteList(before) & ") and after Transform2 it is at (" & NoteList(current) & "), wanted (" & NoteList(wanted) & "); is its subassembly flexible?"
1571         fallbackSuccesses("flexible-move-transform2") = fallbackSuccesses("flexible-move-transform2") + 1
    End If
End Sub

Private Function VirtualComponent() As Object
    ' The one virtual top-level component, or Nothing.
    Dim all As Variant, item As Variant, found As Long
    stepLabel = currentIdentity & ": GetComponents"
1579     all = AssemblyDocument(doc).GetComponents(True)
1580     If IsArray(all) Then
1581         For Each item In all
    stepLabel = currentIdentity & ": IsVirtual"
1583             If item.IsVirtual Then
1584                 found = found + 1
1585                 Set VirtualComponent = item
            End If
        Next item
    End If
1589     If found <> 1 Then Set VirtualComponent = Nothing
End Function

Private Function MakeVirtualComponent(ByVal label As String) As Object
    ' Make Virtual on a placed part (A23b): IComponent2.MakeVirtual2; if no component is virtual afterwards, the component is selected and
    ' IComponent2.MakeVirtual is called (make-virtual-selected). The virtual component has a new name, so it is found again by IsVirtual.
    Dim component As Object, fresh As Object
1596     Set component = components(label)
    stepLabel = currentIdentity & ": MakeVirtual2"
1598     component.MakeVirtual2 False
1599     Set fresh = VirtualComponent()
1600     If fresh Is Nothing Then
1601         RecordMitigation "make-virtual-selected", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
1603         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1605         If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
    stepLabel = currentIdentity & ": MakeVirtual"
1607         component.MakeVirtual
1608         Set fresh = VirtualComponent()
    stepLabel = currentIdentity & ": Name2"
1610         If fresh Is Nothing Then Err.Raise 5, , "No component is virtual after MakeVirtual2(False) and after MakeVirtual of the selected component " & CStr(component.Name2)
1611         fallbackSuccesses("make-virtual-selected") = fallbackSuccesses("make-virtual-selected") + 1
    End If
1613     Set components(label) = fresh
    stepLabel = currentIdentity & ": Name2"
1615     NoteOption "component " & label & " is virtual now (name " & CStr(fresh.Name2) & ")"
1616     Set MakeVirtualComponent = fresh
End Function

Private Function DepthDimension(ByVal model As Object, ByVal wanted As Double) As Object
    ' The depth dimension of the first extrusion of a box part (its first display dimension), which must hold the part's own height.
    Dim feature As Object, display As Object
    stepLabel = currentIdentity & ": FirstFeature"
1623     Set feature = model.FirstFeature()
1624     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1626         If feature.GetTypeName2() = "Extrusion" Then
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
1628             Set display = feature.GetFirstDisplayDimension()
1629             Require display, "The extrusion has no dimension to edit"
    stepLabel = currentIdentity & ": GetDimension2"
1631             Set DepthDimension = display.GetDimension2(0)
1632             Require DepthDimension, "Extrusion depth dimension unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1634             If Abs(CDbl(DepthDimension.SystemValue) - wanted) > 0.000001 Then Err.Raise 5, , "The first dimension of the extrusion is " & CStr(DepthDimension.SystemValue) & " m, not the depth " & CStr(wanted) & " m"
1635             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1638         Set feature = feature.GetNextFeature()
    Loop
1640     Err.Raise 5, , "The part has no Extrusion feature to edit"
End Function

Private Function CopyPartFile(ByVal recipe As String, ByVal file As String) As Object
    ' Open the run's own part file silently and save it under another name beside it. The document is the copy from then on; the original
    ' file on disk is not written. Returns the open copy.
    Dim model As Object, errors As Long, warnings As Long
    stepLabel = currentIdentity & ": OpenDoc6"
1648     Set model = app.OpenDoc6(currentFolder & "\" & recipe & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", errors, warnings)
1649     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " opening " & recipe & " to copy it"
1650     Require model, "The part to copy could not be opened"
1651     SaveModel model, currentFolder & "\" & file & ".sldprt", True
1652     If InStr(extraFiles, Quote(file & ".sldprt")) = 0 Then extraFiles = extraFiles & "," & Quote(file & ".sldprt")
1653     Set CopyPartFile = model
End Function

Private Sub CopyPart(ByVal recipe As String, ByVal file As String)
    ' A23c: the block's file is a copy of P01a made for this recipe (the run's P01a.sldprt is shared with other recipes).
    Dim model As Object
1659     Set model = CopyPartFile(recipe, file)
    stepLabel = currentIdentity & ": CloseDoc"
1661     app.CloseDoc model.GetTitle()
1662     NoteOption file & ".sldprt is a copy of " & recipe & ".sldprt; the original file is not touched"
End Sub

Private Function ConfigurationDepth(ByVal model As Object, ByVal lastDimension As Object, ByVal configName As String) As Double
1666     ActivateConfiguration model, configName, "the part configuration"
    stepLabel = currentIdentity & ": EditRebuild3"
1668     If Not model.EditRebuild3() Then Err.Raise 5, , "Part rebuild failed"
    stepLabel = currentIdentity & ": SystemValue"
1670     ConfigurationDepth = CDbl(lastDimension.SystemValue)
End Function

Private Sub PartConfiguration(ByVal recipe As String, ByVal file As String, ByVal configName As String, ByVal originalMm As Double, ByVal heightMm As Double, ByVal activeName As String)
    ' A26: a copy of the part with a second configuration whose extrusion depth is heightMm (IDimension.SetSystemValue3 for that one
    ' configuration; if both depths do not read back right, the configuration is activated and the value set in this configuration:
    ' config-dimension-this-configuration). Saved with activeName active.
    Dim model As Object, lastDimension As Object, configManager As Object, defaultName As String, original As Double, height As Double
    Dim tallDepth As Double, defaultDepth As Double, addedConfig As Object
1679     Set model = CopyPartFile(recipe, file)
1680     original = originalMm * 0.001
1681     height = heightMm * 0.001
1682     Set lastDimension = DepthDimension(model, original)
    stepLabel = currentIdentity & ": ConfigurationManager"
1684     Set configManager = model.ConfigurationManager
1685     Require configManager, "Configuration configManager unavailable"
    stepLabel = currentIdentity & ": Name"
1687     defaultName = CStr(configManager.ActiveConfiguration.Name)
    stepLabel = currentIdentity & ": AddConfiguration"
1689     Set addedConfig = configManager.AddConfiguration(configName, "", "", 0, "", "")
1690     Require addedConfig, "AddConfiguration returned no configuration: name=" & configName
    stepLabel = currentIdentity & ": SetSystemValue3"
1692     lastDimension.SetSystemValue3 height, swSetValue_InSpecificConfigurations, StringArray1(configName)
1693     tallDepth = ConfigurationDepth(model, lastDimension, configName)
1694     defaultDepth = ConfigurationDepth(model, lastDimension, defaultName)
1695     If Abs(tallDepth - height) > 0.000001 Or Abs(defaultDepth - original) > 0.000001 Then
1696         RecordMitigation "config-dimension-this-configuration", True, True
1697         ActivateConfiguration model, configName, "the new configuration"
    stepLabel = currentIdentity & ": SetSystemValue3"
1699         lastDimension.SetSystemValue3 height, swSetValue_InThisConfiguration, Nothing
1700         tallDepth = ConfigurationDepth(model, lastDimension, configName)
1701         defaultDepth = ConfigurationDepth(model, lastDimension, defaultName)
1702         If Abs(tallDepth - height) > 0.000001 Or Abs(defaultDepth - original) > 0.000001 Then Err.Raise 5, , "Configuration depths read back " & configName & " " & CStr(tallDepth) & " m and " & defaultName & " " & CStr(defaultDepth) & " m, wanted " & CStr(height) & " and " & CStr(original) & ", after SetSystemValue3 for the specific configuration and for this configuration"
1703         fallbackSuccesses("config-dimension-this-configuration") = fallbackSuccesses("config-dimension-this-configuration") + 1
    End If
1705     ActivateConfiguration model, IIf(activeName = "Default", defaultName, activeName), "the part configuration"
1706     NoteOption file & ".sldprt: configurations " & defaultName & " depth " & CStr(defaultDepth) & " m, " & configName & " depth " & CStr(tallDepth) & " m"
1707     SaveModel model, currentFolder & "\" & file & ".sldprt", True
    stepLabel = currentIdentity & ": CloseDoc"
1709     app.CloseDoc model.GetTitle()
End Sub

Private Sub SourceEdit(ByVal recipe As String, ByVal file As String, ByVal originalMm As Double, ByVal heightMm As Double)
    ' A23c: change the source part to heightMm high (the extrusion depth of the recipe's copy), rebuild it, go back to the assembly,
    ' rebuild that (the reference is updated) and read the block's top back from its box (padded about 0.44 mm).
    Dim keyName As Variant, label As String, component As Object, model As Object, lastDimension As Object, active As Object, errors As Long, box As Variant, topMm As Double
    stepLabel = currentIdentity & ": Keys"
1717     For Each keyName In partFiles.Keys
1718         If partFiles(keyName) = file Then label = CStr(keyName)
    Next keyName
1720     If Len(label) = 0 Then Err.Raise 5, , "No component was placed from " & file
1721     Set component = components(label)
    stepLabel = currentIdentity & ": GetModelDoc2"
1723     Set model = component.GetModelDoc2()
1724     Require model, "Component model is not loaded"
    stepLabel = currentIdentity & ": ActivateDoc3"
1726     Set active = app.ActivateDoc3(model.GetTitle(), False, swRebuildActiveDoc, errors)
1727     Require active, "Part activation failed"
1728     Set lastDimension = DepthDimension(model, originalMm * 0.001)
    stepLabel = currentIdentity & ": SystemValue"
1730     lastDimension.SystemValue = heightMm * 0.001
    stepLabel = currentIdentity & ": EditRebuild3"
1732     If Not model.EditRebuild3() Then Err.Raise 5, , "Part rebuild failed"
    stepLabel = currentIdentity & ": ActivateDoc3"
1734     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1735     Require active, "Assembly activation failed"
    stepLabel = currentIdentity & ": ForceRebuild3"
1737     If Not doc.ForceRebuild3(False) Then Err.Raise 5, , "Assembly rebuild failed"
1738     Set component = components(label)
    stepLabel = currentIdentity & ": GetBox"
1740     box = component.GetBox(False, False)
1741     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the update"
1742     topMm = CDbl(box(5)) * 1000#
1743     NoteOption "source " & file & ".sldprt edited to " & CStr(heightMm) & " mm high; the block in the assembly now reaches z = " & CStr(topMm) & " mm (box padded about 0.44)"
1744     If Abs(topMm - heightMm) > 1# Then Err.Raise 5, , "The block is not " & CStr(heightMm) & " mm high after the reference update: its box top is at z = " & CStr(topMm) & " mm"
End Sub

Private Function ReferencePlaneAt(ByVal baseName As String, ByVal offset As Double) As Object
    ' A reference plane parallel to a default plane (XY Front, XZ Top, YZ Right) at an offset (metres): the mirror plane.
    Dim feature As Object, count As Long, wanted As Long, made As Object
1750     wanted = InStr(1, "XY XZ YZ", baseName, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": ClearSelection2"
1752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": FirstFeature"
1754     Set feature = doc.FirstFeature()
1755     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1757         If feature.GetTypeName2() = "RefPlane" Then
1758             If count = wanted Then Exit Do
1759             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1762         Set feature = feature.GetNextFeature()
    Loop
1764     Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1766     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1767     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1769         Set made = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1770         Require made, "Reference plane creation failed"
1771         Set feature = NewestFeature()
    End If
1773     Set ReferencePlaneAt = feature
End Function

Private Function ComponentNames() As Object
    Dim names As Object, all As Variant, item As Variant
1778     Set names = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1780     all = AssemblyDocument(doc).GetComponents(True)
1781     If IsArray(all) Then
1782         For Each item In all
    stepLabel = currentIdentity & ": Name2"
1784             names(CStr(item.Name2)) = True
        Next item
    End If
1787     Set ComponentNames = names
End Function

Private Function NewComponents(ByVal before As Object) As Variant
    ' The top-level components that were not there before, ordered by the number at the end of their instance name.
    Dim all As Variant, item As Variant, found() As Object, count As Long, i As Long, j As Long, holder As Object
    stepLabel = currentIdentity & ": GetComponents"
1794     all = AssemblyDocument(doc).GetComponents(True)
1795     If IsArray(all) Then
1796         For Each item In all
    stepLabel = currentIdentity & ": Exists"
1798             If Not before.Exists(CStr(item.Name2)) Then
1799                 ReDim Preserve found(count)
1800                 Set found(count) = item
1801                 count = count + 1
            End If
        Next item
    End If
1805     If count = 0 Then
1806         NewComponents = Array()
1807         Exit Function
    End If
1809     For i = 0 To count - 2
1810         For j = 0 To count - 2 - i
1811             If InstanceSuffix(found(j)) > InstanceSuffix(found(j + 1)) Then
1812                 Set holder = found(j)
1813                 Set found(j) = found(j + 1)
1814                 Set found(j + 1) = holder
            End If
        Next j
    Next i
1818     NewComponents = found
End Function

Private Function InstanceSuffix(ByVal component As Object) As Long
    Dim text As String
    stepLabel = currentIdentity & ": Name2"
1824     text = CStr(component.Name2)
1825     text = Mid$(text, InStrRev(text, "-") + 1)
1826     If IsNumeric(text) Then InstanceSuffix = CLng(text)
End Function

Private Function MirrorCall(ByVal plane As Object, ByVal sourceComponent As Object, ByVal newPart As Boolean, ByVal path As String, ByVal orientation As Long) As Variant
    ' One MirrorComponents3 call, with empty array arguments as empty arrays and, if SolidWorks refuses that, as Nothing.
    Dim form As Long, arrays As Boolean, instance As Variant, mirrored As Variant, names As Variant, orientations As Variant, result As Variant
1832     For form = 0 To 1
1833         arrays = (form = 0)
1834         If arrays Then
1835             instance = Array()
1836             mirrored = Array()
1837             names = Array()
1838             orientations = Array()
        Else
1840             Set instance = Nothing
1841             Set mirrored = Nothing
1842             Set names = Nothing
1843             Set orientations = Nothing
        End If
1845         If newPart Then
1846             mirrored = ObjectArray1(sourceComponent)
1847             names = StringArray1(path)
        Else
1849             instance = ObjectArray1(sourceComponent)
1850             orientations = LongArray1(orientation)
1851             If arrays Then names = Array() Else Set names = Nothing
        End If
    stepLabel = currentIdentity & ": ClearSelection2"
1854         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": MirrorComponents3"
1856         result = AssemblyDocument(doc).MirrorComponents3(plane, instance, orientations, True, mirrored, False, names, IIf(newPart, swMirrorNameCustom, swMirrorNameSuffix), "", currentFolder, 1, False, False, False)
1857         NoteOption "MirrorComponents3 (" & IIf(arrays, "empty", "Nothing for the empty") & " arrays, orientation " & CStr(orientation) & ") returned " & IIf(IsArray(result), "a result", "nothing")
1858         If IsArray(result) Then
1859             If form = 1 Then fallbackSuccesses("mirror-empty-array-nothing") = fallbackSuccesses("mirror-empty-array-nothing") + 1
1860             MirrorCall = result
1861             Exit Function
        End If
1863         If arrays Then RecordMitigation "mirror-empty-array-nothing", True, True
    Next form
1865     Err.Raise 5, , "MirrorComponents3 returned nothing with empty arrays and with Nothing for them (orientation " & CStr(orientation) & ")"
End Function

Private Sub MirrorComponent(ByVal sourceLabel As String, ByVal newLabel As String, ByVal normal As String, ByVal offset As Double, ByVal newPart As Boolean, ByVal partFile As String, ByVal corner As Variant, ByVal orientationList As Variant)
    ' A20: Mirror Components. IAssemblyDoc.MirrorComponents3 about a reference plane at the recipe's offset (metres), once as a same-file instance
    ' (a/b) and once as a new part file saved beside the top file (c). For an instance the component orientation (an enum whose axes depend on
    ' the plane) is tried in turn until the part's rounded corner lands on the mirrored corner (mirror-orientation-next); an empty array argument
    ' that is refused is passed as Nothing (mirror-empty-array-nothing); a mirrored part file that is not on disk is saved from its document
    ' (mirror-part-saved).
    Dim sourceComponent As Object, plane As Object, before As Object, number As Long, result As Variant, item As Variant, madeComponent As Object
    Dim values As Variant, point(2) As Double, wanted(2) As Double, axisIndex As Long, r As Long, c As Long, worst As Double, path As String
1876     Set sourceComponent = components(sourceLabel)
1877     axisIndex = InStr(1, "XYZ", normal, vbBinaryCompare) - 1
1878     Set plane = ReferencePlaneAt(IIf(normal = "X", "YZ", IIf(normal = "Y", "XZ", "XY")), offset)
1879     Require plane, "The mirror plane was not made"
1880     path = currentFolder & "\" & partFile & ".sldprt"
1881     For c = 0 To 2
1882         wanted(c) = CDbl(corner(c))
    Next c
1884     wanted(axisIndex) = 2# * offset * 1000# - CDbl(corner(axisIndex))
1885     Set before = ComponentNames()
1886     For number = 0 To UBound(orientationList)
1887         If number > 0 Then
1888             RecordMitigation "mirror-orientation-next", True, True
    stepLabel = currentIdentity & ": EditUndo2"
1890             doc.EditUndo2 1
        End If
1892         result = MirrorCall(plane, sourceComponent, newPart, path, CLng(orientationList(number)))
1893         Set madeComponent = Nothing
1894         For Each item In result
1895             If IsObject(item) And madeComponent Is Nothing Then Set madeComponent = item
        Next item
1897         If madeComponent Is Nothing Then
1898             result = NewComponents(before)
1899             If UBound(result) >= 0 Then Set madeComponent = result(0)
        End If
1901         Require madeComponent, "MirrorComponents3 made no new component"
1902         If newPart Then Exit For
    stepLabel = currentIdentity & ": GetTotalTransform"
1904         values = madeComponent.GetTotalTransform(True).ArrayData
1905         worst = 0
1906         For r = 0 To 2
1907             point(r) = CDbl(values(9 + r)) * 1000#
1908             For c = 0 To 2
1909                 point(r) = point(r) + CDbl(values(3 * c + r)) * CDbl(corner(c))
            Next c
1911             If Abs(point(r) - wanted(r)) > worst Then worst = Abs(point(r) - wanted(r))
        Next r
1913         If worst <= 0.5 Then
1914             If number > 0 Then fallbackSuccesses("mirror-orientation-next") = fallbackSuccesses("mirror-orientation-next") + 1
1915             NoteOption "mirror orientation " & CStr(orientationList(number)) & " puts the rounded corner at (" & NoteList(point) & ") mm"
1916             Exit For
        End If
1918         NoteOption "mirror orientation " & CStr(orientationList(number)) & " puts the rounded corner at (" & NoteList(point) & ") mm, wanted (" & NoteList(wanted) & ")"
1919         If number = UBound(orientationList) Then Err.Raise 5, , "No component orientation of MirrorComponents3 puts the rounded corner at (" & NoteList(wanted) & ") mm"
    Next number
1921     If newPart Then
1922         If Len(Dir$(path)) = 0 Then
1923             RecordMitigation "mirror-part-saved", True, True
    stepLabel = currentIdentity & ": GetModelDoc2"
1925             SaveModel madeComponent.GetModelDoc2(), path, True
1926             fallbackSuccesses("mirror-part-saved") = fallbackSuccesses("mirror-part-saved") + 1
        End If
1928         If InStr(extraFiles, Quote(partFile & ".sldprt")) = 0 Then extraFiles = extraFiles & "," & Quote(partFile & ".sldprt")
    End If
1930     Set components(newLabel) = madeComponent
    stepLabel = currentIdentity & ": EditRebuild3"
1932     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild after the mirror failed"
    stepLabel = currentIdentity & ": Name2"
1934     NoteOption newLabel & " is " & CStr(madeComponent.Name2) & IIf(newPart, " (new part " & partFile & ".sldprt)", " (an instance of " & CStr(sourceComponent.Name2) & ")")
End Sub

Private Function PatternFromFeatureData(ByVal seed As Object, ByVal axis As Object, ByVal count As Long, ByVal spacing As Double) As Object
    ' The 2024 interop's ILocalLinearPatternFeatureData (CreateDefinition(swFmLocalLPattern) then CreateFeature).
    Dim definition As Object
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1941     Set definition = doc.FeatureManager.CreateDefinition(swFmLocalLPattern)
1942     Require definition, "CreateDefinition(swFmLocalLPattern) returned nothing"
    stepLabel = currentIdentity & ": SeedComponentArray"
1944     definition.SeedComponentArray = ObjectArray1(seed)
    stepLabel = currentIdentity & ": D1Axis"
1946     Set definition.D1Axis = axis
    stepLabel = currentIdentity & ": D1Spacing"
1948     definition.D1Spacing = spacing
    stepLabel = currentIdentity & ": D1TotalInstances"
1950     definition.D1TotalInstances = count
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1952     Set PatternFromFeatureData = doc.FeatureManager.CreateFeature(definition)
End Function

Private Function ComponentPattern(ByVal label As String, ByVal circular As Boolean, ByVal direction1 As Variant, ByVal count1 As Long, ByVal spacing1 As Double, ByVal direction2 As Variant, ByVal count2 As Long, ByVal spacing2 As Double) As Object
    ' A21 and A22: a linear or circular component pattern of one component (a part or a whole subassembly). Plans, in order:
    ' FeatureLinearPattern3 (linear) / FeatureCircularPattern5 with the components at mark 1 and the axis at mark 2, then the axis at mark 1 and
    ' the components at mark 4 (circular-pattern-marks), then for the linear one the pattern feature data of the 2024 interop
    ' (pattern-feature-data). The instances are the components that were not there before; the seed is #1. For a circular pattern spacing1 is
    ' the whole angle (radians) and count1 the number of instances.
    Dim seed As Object, axis1 As Object, axis2 As Object, data As Object, feature As Object, before As Object, plan As Long, fresh As Variant
    Dim marks As Variant, total As Long, text As String, fallback As String
1963     Set seed = components(label)
1964     Set before = ComponentNames()
1965     Set axis1 = WorldAxis(CDbl(direction1(0)), CDbl(direction1(1)), CDbl(direction1(2)))
1966     If count2 > 1 Then Set axis2 = WorldAxis(CDbl(direction2(0)), CDbl(direction2(1)), CDbl(direction2(2)))
1967     total = count1 * count2
1968     fallback = IIf(circular, "circular-pattern-marks", "pattern-feature-data")
1969     For plan = 0 To 1
1970         If plan > 0 Then RecordMitigation fallback, True, True
    stepLabel = currentIdentity & ": ClearSelection2"
1972         doc.ClearSelection2 True
1973         Set feature = Nothing
1974         If plan = 1 And Not circular Then
1975             text = "pattern feature data"
1976             Set feature = PatternFromFeatureData(seed, axis1, count1, spacing1)
        Else
1978             If circular Then
1979                 If plan = 0 Then marks = Array(1, 2) Else marks = Array(4, 1)
1980                 text = IIf(plan = 0, "components mark 1, axis mark 2", "axis mark 1, components mark 4")
            Else
1982                 marks = Array(1, 2)
1983                 text = "FeatureLinearPattern3"
            End If
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1986             Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1988             data.Mark = CLng(marks(0))
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1990             If Not seed.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1992             If Not axis1.Select2(True, CLng(marks(1))) Then Err.Raise 5, , "Component pattern axis selection failed"
1993             If count2 > 1 Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1995                 If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
            End If
1997             If circular Then
    stepLabel = currentIdentity & ": FeatureCircularPattern5"
1999                 Set feature = doc.FeatureManager.FeatureCircularPattern5(count1, spacing1, False, "", False, True, False, False, False, False, 1, 0#, "", False)
            Else
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2002                 Set feature = doc.FeatureManager.FeatureLinearPattern3(count1, spacing1, count2, spacing2, False, False, "", "", False, False)
            End If
        End If
2005         NoteOption "component pattern of " & label & " (" & text & ") returned " & IIf(feature Is Nothing, "nothing", "a feature")
2006         If Not feature Is Nothing Then
2007             If plan > 0 Then fallbackSuccesses(fallback) = fallbackSuccesses(fallback) + 1
2008             Exit For
        End If
2010         If circular And plan = 1 Then Exit For
    Next plan
2012     Require feature, "Every plan of the component pattern of " & label & " returned nothing"
2013     fresh = NewComponents(before)
2014     If UBound(fresh) + 1 <> total - 1 Then Err.Raise 5, , "The component pattern of " & label & " made " & CStr(UBound(fresh) + 1) & " new components, wanted " & CStr(total - 1)
2015     patternInstances(label) = fresh
2016     NoteOption "component pattern of " & label & " made " & CStr(total - 1) & " new instances"
2017     Set ComponentPattern = feature
End Function

Private Sub CheckState(ByVal path As String, ByVal config As Variant, ByVal external As Variant, ByVal flexible As Variant, ByVal mirroredPart As Variant)
    ' What expect.json says of an instance beyond its pose: config (the configuration the component references), external (a file link or a
    ' virtual copy), flexible (the solving option of the subassembly instance it is in) and mirroredPart (it is the new part file).
    Dim topLabel As String, component As Object, direct As Boolean, text As String, virtual As Boolean, solving As Long, stem As String
2024     topLabel = path
2025     If InStr(topLabel, "/") > 0 Then topLabel = Left$(topLabel, InStr(topLabel, "/") - 1)
2026     If InStr(topLabel, "#") > 0 Then topLabel = Left$(topLabel, InStr(topLabel, "#") - 1)
    stepLabel = currentIdentity & ": Exists"
2028     If Not components.Exists(topLabel) Then Exit Sub
2029     direct = (InStr(path, "/") = 0)
2030     Set component = components(topLabel)
2031     On Error Resume Next
2032     If direct And Not IsEmpty(config) Then
    stepLabel = currentIdentity & ": ReferencedConfiguration"
2034         If CStr(component.ReferencedConfiguration) <> CStr(config) Then text = text & path & ": references configuration " & CStr(component.ReferencedConfiguration) & ", expected " & CStr(config) & "; "
    End If
2036     If direct And Not IsEmpty(external) Then
    stepLabel = currentIdentity & ": IsVirtual"
2038         virtual = component.IsVirtual
2039         If virtual = CBool(external) Then
2040             text = text & path & ": " & IIf(virtual, "a virtual copy", "a link to its own file") & ", expected " & IIf(CBool(external), "a link", "a virtual copy") & "; "
        ElseIf CBool(external) Then
    stepLabel = currentIdentity & ": GetPathName"
2043             If LCase$(Right$(CStr(component.GetPathName()), 7)) <> ".sldprt" Then text = text & path & ": path " & CStr(component.GetPathName()) & " is not a part file; "
        End If
    End If
2046     If Not IsEmpty(flexible) Then
    stepLabel = currentIdentity & ": Solving"
2048         solving = CLng(component.Solving)
2049         If (solving = swComponentFlexibleSolving) <> CBool(flexible) Then text = text & path & ": its subassembly is " & IIf(solving = swComponentFlexibleSolving, "flexible", "rigid") & ", expected " & IIf(CBool(flexible), "flexible", "rigid") & "; "
    End If
2051     If direct And Not IsEmpty(mirroredPart) Then
    stepLabel = currentIdentity & ": GetPathName"
2053         stem = FileStem(CStr(component.GetPathName()))
    stepLabel = currentIdentity & ": GetPathName"
2055         If stem <> CStr(mirroredPart) Then text = text & path & ": made from " & CStr(component.GetPathName()) & ", expected the new part " & CStr(mirroredPart) & "; "
    End If
2057     If Err.Number <> 0 Then text = text & path & ": cannot read its state (" & Err.Description & "); "
2058     On Error GoTo 0
2059     If Len(text) > 0 Then placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & Left$(text, Len(text) - 2)
End Sub

Private Sub CheckBox(ByVal wanted As Variant)
    ' The union of the top-level components' boxes against expect.json's bbox (mm) (A20, where t and R are not scored). IComponent2.GetBox is
    ' padded by about 0.44 mm on every side, so the tolerance is 0.6 mm.
    Dim keyName As Variant, box As Variant, got(5) As Double, i As Long, first As Boolean, worst As Double, component As Object, reason As String
2066     first = True
2067     On Error Resume Next
    stepLabel = currentIdentity & ": Keys"
2069     For Each keyName In components.Keys
2070         Set component = components(keyName)
    stepLabel = currentIdentity & ": GetBox"
2072         box = component.GetBox(False, False)
2073         If IsArray(box) Then
2074             For i = 0 To 2
2075                 If first Or CDbl(box(i)) * 1000# < got(i) Then got(i) = CDbl(box(i)) * 1000#
2076                 If first Or CDbl(box(i + 3)) * 1000# > got(i + 3) Then got(i + 3) = CDbl(box(i + 3)) * 1000#
            Next i
2078             first = False
        Else
2080             reason = "component box unavailable"
        End If
    Next keyName
2083     If Err.Number <> 0 Then reason = Err.Description
2084     On Error GoTo 0
2085     If Len(reason) > 0 Or first Then
2086         placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & "bbox: cannot read it (" & reason & ")"
2087         Exit Sub
    End If
2089     For i = 0 To 5
2090         If Abs(got(i) - CDbl(wanted(i))) > worst Then worst = Abs(got(i) - CDbl(wanted(i)))
    Next i
2092     If worst > 0.6 Then placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & "bbox (" & NoteList(got) & ") mm, expected (" & NoteList(wanted) & ") (box padded about 0.44 mm)"
End Sub

Private Sub BeginSubassembly(ByVal file As String)
    ' The subassembly is built first, in a document of its own; the top assembly's state is put aside until EndSubassembly.
    stepLabel = currentIdentity & ": Add"
2098     subStack.Add Array(doc, components, loadedDocs, currentScope)
2099     Set components = CreateObject("Scripting.Dictionary")
2100     Set loadedDocs = New Collection
2101     currentScope = file
    stepLabel = currentIdentity & ": NewDocument"
2103     Set doc = app.NewDocument(ResolveTemplate("assembly"), 0, 0#, 0#)
2104     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened for the subassembly " & file
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
2106     doc.ShowFeatureErrorDialog = False
End Sub

Private Sub EndSubassembly(ByVal file As String)
    ' Save the subassembly under its recipe name beside the top file, close it, and activate the top assembly again.
    Dim saved As Variant, itemName As Variant, title As Variant, errors As Long, active As Object
    stepLabel = currentIdentity & ": EditRebuild3"
2113     If Not doc.EditRebuild3() Then Err.Raise 5, , "Subassembly rebuild failed"
    stepLabel = currentIdentity & ": Keys"
2115     For Each itemName In components.Keys
    stepLabel = currentIdentity & ": Name2"
2117         localNames(file & "|" & CStr(itemName)) = CStr(components(itemName).Name2)
    Next itemName
2119     BlankProperties
2120     SaveFile currentFolder & "\" & file & ".sldasm"
    stepLabel = currentIdentity & ": CloseDoc"
2122     app.CloseDoc doc.GetTitle()
2123     For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
2125         app.CloseDoc CStr(title)
    Next title
    stepLabel = currentIdentity & ": Count"
2128     saved = subStack(subStack.Count)
    stepLabel = currentIdentity & ": Remove"
2130     subStack.Remove subStack.Count
2131     Set doc = saved(0)
2132     Set components = saved(1)
2133     Set loadedDocs = saved(2)
2134     currentScope = CStr(saved(3))
2135     If InStr(extraFiles, Quote(file & ".sldasm")) = 0 Then extraFiles = extraFiles & "," & Quote(file & ".sldasm")
    stepLabel = currentIdentity & ": ActivateDoc3"
2137     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
2138     Require active, "Assembly activation failed"
2139     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
End Sub

Private Sub PickReference(ByVal componentName As String, ByVal which As String, ByVal appendSelection As Boolean)
    ' A component's origin point or default plane (Front, Top, Right), or the assembly's own when componentName is empty: SelectByID2 of
    ' Name@Instance@Assembly. The names are localised, so the planes and the origin are found by position and type. The selection count
    ' must grow by one; the return value alone is not trusted.
    Dim model As Object, component As Object, feature As Object, planes(2) As String, origin As String, count As Long
    Dim baseName As String, kind As String, title As String, fullName As String, returned As Boolean
    Dim before As Long, after As Long, attempts As Long, i As Long
2149     If Len(componentName) > 0 Then
2150         Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
2152         Set model = component.GetModelDoc2()
2153         Require model, "Component model is not loaded"
    Else
2155         Set model = doc
    End If
2157     origin = "Origin"
    stepLabel = currentIdentity & ": FirstFeature"
2159     Set feature = model.FirstFeature()
2160     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2162         If feature.GetTypeName2() = "RefPlane" And count < 3 Then
    stepLabel = currentIdentity & ": Name"
2164             planes(count) = CStr(feature.Name)
2165             count = count + 1
        ElseIf feature.GetTypeName2() = "OriginProfileFeature" Then
    stepLabel = currentIdentity & ": Name"
2168             origin = CStr(feature.Name)
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2171         Set feature = feature.GetNextFeature()
    Loop
2173     If count <> 3 Then Err.Raise 5, , "The document has " & CStr(count) & " default reference planes, not 3"
2174     If which = "Origin" Then
2175         baseName = "Point1@" & origin
2176         kind = "EXTSKETCHPOINT"
    Else
2178         baseName = planes(IIf(which = "Front", 0, IIf(which = "Top", 1, 2)))
2179         kind = "PLANE"
    End If
    stepLabel = currentIdentity & ": GetTitle"
2182     title = doc.GetTitle()
2183     If LCase$(Right$(title, 7)) = ".sldasm" Then title = Left$(title, Len(title) - 7)
2184     attempts = 1
2185     If Len(componentName) > 0 Then attempts = 2
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2187     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
2188     For i = 0 To attempts - 1
2189         If Len(componentName) = 0 Then
2190             fullName = baseName
        ElseIf i = 0 Then
    stepLabel = currentIdentity & ": Name2"
2193             fullName = baseName & "@" & component.Name2 & "@" & title
        Else
    stepLabel = currentIdentity & ": Name2"
2196             fullName = baseName & "@" & component.Name2
        End If
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2199         returned = doc.Extension.SelectByID2(fullName, kind, 0#, 0#, 0#, appendSelection, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2201         after = doc.SelectionManager.GetSelectedObjectCount2(-1)
2202         If after = before + 1 Then
2203             If i > 0 Then
2204                 RecordMitigation "reference-select-without-assembly-name", True, True
2205                 fallbackSuccesses("reference-select-without-assembly-name") = fallbackSuccesses("reference-select-without-assembly-name") + 1
            End If
2207             Exit Sub
        End If
    Next i
2210     Err.Raise 5, , "Selecting " & kind & " " & which & " of " & componentName & " in the assembly did not select it: SelectByID2 returned " & CStr(returned) & ", " & CStr(before) & " selected before and " & CStr(after) & " after (last name tried: " & fullName & ")"
End Sub

Private Function TryMate(ByVal mateName As String, ByVal number As Long, ByVal planLabel As String, ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    ' One AddMate5 attempt of a coincident, distance or angle limit mate: its inputs and its error code go to the log. Nothing when refused.
    Dim errors As Long, made As Object, selected As Long
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2217     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
2218     If selected <> 2 Then Err.Raise 5, , "Mate " & mateName & ": " & CStr(selected) & " objects selected, not 2" & SelectionSummary()
    stepLabel = currentIdentity & ": AddMate5"
2220     Set made = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
2221     AppendLog currentFolder, currentIdentity, "option", 0, 0, "mate " & mateName & " plan " & CStr(number) & " (" & planLabel & "): AddMate5" & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, angle, angleUpper, angleLower)) & " -> error " & CStr(errors) & ", " & IIf(made Is Nothing, "no mate", "a mate")
2222     If errors = swAddMateError_NoError Then Set TryMate = made
End Function

Private Function PoseError(ByVal label As String) As Double
    ' How far (metres) a placed component is from the pose it was inserted at.
    Dim wanted As Variant, values As Variant, i As Long, worst As Double
2228     wanted = poses(currentScope & "|" & label)
    stepLabel = currentIdentity & ": GetTotalTransform"
2230     values = components(label).GetTotalTransform(True).ArrayData
2231     For i = 9 To 11
2232         If Abs(CDbl(values(i)) - CDbl(wanted(i))) > worst Then worst = Abs(CDbl(values(i)) - CDbl(wanted(i)))
    Next i
2234     PoseError = worst
End Function

Private Sub RememberMate(ByVal mateName As String)
    ' The newest mate feature is the last sub-feature of the assembly's MateGroup.
    Dim group As Object, feature As Object, newest As Object
    stepLabel = currentIdentity & ": FirstFeature"
2241     Set feature = doc.FirstFeature()
2242     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2244         If feature.GetTypeName2() = "MateGroup" Then Set group = feature
    stepLabel = currentIdentity & ": GetNextFeature"
2246         Set feature = feature.GetNextFeature()
    Loop
2248     Require group, "The assembly has no MateGroup feature"
    stepLabel = currentIdentity & ": GetFirstSubFeature"
2250     Set feature = group.GetFirstSubFeature()
2251     Do While Not feature Is Nothing
2252         Set newest = feature
    stepLabel = currentIdentity & ": GetNextSubFeature"
2254         Set feature = feature.GetNextSubFeature()
    Loop
2256     Require newest, "The MateGroup has no mate"
2257     Set mateFeatures(mateName) = newest
End Sub

Private Sub SuppressMate(ByVal mateName As String)
    Dim feature As Object, states As Variant
    stepLabel = currentIdentity & ": Exists"
2263     If Not mateFeatures.Exists(mateName) Then Err.Raise 5, , "No mate named " & mateName & " was made before this step"
2264     Set feature = mateFeatures(mateName)
    stepLabel = currentIdentity & ": SetSuppression2"
2266     If Not feature.SetSuppression2(swSuppressFeature, swThisConfiguration, Empty) Then Err.Raise 5, , "Suppressing mate " & mateName & " failed"
    stepLabel = currentIdentity & ": IsSuppressed2"
2268     states = feature.IsSuppressed2(swThisConfiguration, Empty)
2269     If Not IsArray(states) Then Err.Raise 5, , "Mate " & mateName & ": IsSuppressed2 returned no array after SetSuppression2"
2270     If Not states(LBound(states)) Then Err.Raise 5, , "Mate " & mateName & " is not suppressed after SetSuppression2"
End Sub

Private Function LocateComponent(ByVal path As String) As Object
    ' The component an answer-key path ("mid/pair/block") names: the top-level label, then each subassembly's localName instance name
    ' found among IComponent2.GetChildren.
    Dim labels As Variant, i As Long, component As Object, file As String, localName As String, children As Variant, child As Variant
    Dim matches As Long, found As Object, suffix As String, topLabel As String, instanceNumber As Long, instances As Variant
2278     labels = Split(path, "/")
2279     topLabel = CStr(labels(0))
2280     instanceNumber = 1
2281     If InStr(topLabel, "#") > 0 Then
        ' pair#2 is the second instance of a component pattern (the seed is #1)
2283         instanceNumber = CLng(Mid$(topLabel, InStr(topLabel, "#") + 1))
2284         topLabel = Left$(topLabel, InStr(topLabel, "#") - 1)
    End If
    stepLabel = currentIdentity & ": Exists"
2287     If Not components.Exists(topLabel) Then Err.Raise 5, , "No component " & topLabel & " in the assembly"
2288     Set component = components(topLabel)
2289     If instanceNumber > 1 Then
    stepLabel = currentIdentity & ": Exists"
2291         If Not patternInstances.Exists(topLabel) Then Err.Raise 5, , "Component " & topLabel & " has no pattern instance " & CStr(instanceNumber)
2292         instances = patternInstances(topLabel)
2293         If instanceNumber - 2 > UBound(instances) Then Err.Raise 5, , "Component " & topLabel & " has no pattern instance " & CStr(instanceNumber)
2294         Set component = instances(instanceNumber - 2)
    End If
    stepLabel = currentIdentity & ": Exists"
2297     If fileOfLabel.Exists("|" & topLabel) Then file = fileOfLabel("|" & topLabel)
2298     For i = 1 To UBound(labels)
    stepLabel = currentIdentity & ": Exists"
2300         If Not localNames.Exists(file & "|" & CStr(labels(i))) Then Err.Raise 5, , "Subassembly " & file & " has no component " & CStr(labels(i))
2301         localName = localNames(file & "|" & CStr(labels(i)))
2302         matches = 0
    stepLabel = currentIdentity & ": GetChildren"
2304         children = component.GetChildren()
2305         If IsArray(children) Then
2306             For Each child In children
    stepLabel = currentIdentity & ": Name2"
2308                 suffix = CStr(child.Name2)
2309                 If InStrRev(suffix, "/") > 0 Then suffix = Mid$(suffix, InStrRev(suffix, "/") + 1)
2310                 If suffix = localName Then
2311                     matches = matches + 1
2312                     Set found = child
                End If
            Next child
        End If
    stepLabel = currentIdentity & ": Name2"
2317         If matches <> 1 Then Err.Raise 5, , CStr(matches) & " children of " & CStr(component.Name2) & " are named " & localName
2318         Set component = found
    stepLabel = currentIdentity & ": Exists"
2320         If fileOfLabel.Exists(file & "|" & CStr(labels(i))) Then file = fileOfLabel(file & "|" & CStr(labels(i))) Else file = ""
    Next i
2322     Set LocateComponent = component
End Function

Private Sub CheckPlacement(ByVal path As String, ByVal t As Variant, ByVal rotation As Variant, ByVal scoreT As Boolean, ByVal scoreR As Boolean)
    ' Round 19: the world transform of one leaf instance against expect.json (t 0.01 mm, R 1e-4). ArrayData is row-vector: array row i is
    ' the world image of local axis i, so R(i, j) = values(3 * j + i). A mismatch is a problem for the report, never an error.
    Dim component As Object, values As Variant, i As Long, j As Long, worst As Double, worstSame As Double, worstFlipped As Double, reason As String
2329     On Error Resume Next
2330     Set component = LocateComponent(path)
    stepLabel = currentIdentity & ": GetTotalTransform"
2332     If Err.Number = 0 Then values = component.GetTotalTransform(True).ArrayData
2333     If Err.Number <> 0 Then reason = Err.Description
2334     On Error GoTo 0
2335     If Len(reason) > 0 Or component Is Nothing Then
2336         placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & path & ": cannot read it (" & reason & ")"
2337         Exit Sub
    End If
2339     placementChecked = placementChecked + 1
2340     If scoreT Then
2341         For i = 0 To 2
2342             If Abs(CDbl(values(9 + i)) * 1000# - CDbl(t(i))) > worst Then worst = Abs(CDbl(values(9 + i)) * 1000# - CDbl(t(i)))
        Next i
2344         If worst > 0.01 Then placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & path & ": t = (" & NoteList(Array(CDbl(values(9)) * 1000#, CDbl(values(10)) * 1000#, CDbl(values(11)) * 1000#)) & ") mm, expected (" & NoteList(t) & ")"
    End If
2346     If scoreR Then
2347         For i = 0 To 2
2348             For j = 0 To 2
2349                 If Abs(CDbl(values(3 * j + i)) - CDbl(rotation(3 * i + j))) > worstSame Then worstSame = Abs(CDbl(values(3 * j + i)) - CDbl(rotation(3 * i + j)))
2350                 If Abs(CDbl(values(3 * i + j)) - CDbl(rotation(3 * i + j))) > worstFlipped Then worstFlipped = Abs(CDbl(values(3 * i + j)) - CDbl(rotation(3 * i + j)))
            Next j
        Next i
2353         If worstSame > 0.0001 Then placementProblems = placementProblems & IIf(Len(placementProblems) > 0, "; ", "") & path & ": R differs from expect.json by " & NoteNumber(worstSame) & IIf(worstFlipped <= 0.0001, " (it matches when read the other way round)", "")
    End If
End Sub

Private Sub RefreshComponents()
    ' A component object fetched before the rebuild may be stale: fetch every top-level one again by its instance name.
    Dim keys As Variant, key As Variant, fresh As Object
    Dim instances As Variant, i As Long
    stepLabel = currentIdentity & ": Keys"
2362     keys = components.Keys
2363     For Each key In keys
    stepLabel = currentIdentity & ": GetComponentByName"
2365         Set fresh = AssemblyDocument(doc).GetComponentByName(CStr(components(key).Name2))
2366         If Not fresh Is Nothing Then Set components(key) = fresh
    Next key
    stepLabel = currentIdentity & ": Keys"
2369     keys = patternInstances.Keys
2370     For Each key In keys
2371         instances = patternInstances(key)
2372         For i = 0 To UBound(instances)
    stepLabel = currentIdentity & ": GetComponentByName"
2374             Set fresh = AssemblyDocument(doc).GetComponentByName(CStr(instances(i).Name2))
2375             If Not fresh Is Nothing Then Set instances(i) = fresh
        Next i
2377         patternInstances(key) = instances
    Next key
End Sub

Private Sub FinishPlacements()
2382     If placementChecked + placementSkipped = 0 And Len(placementProblems) = 0 Then Exit Sub
2383     If Len(placementProblems) = 0 Then
2384         placementReport = "pass (" & CStr(placementChecked) & " instances read back, " & CStr(placementSkipped) & " suppressed not read)"
    Else
2386         placementReport = "fail (" & CStr(UBound(Split(placementProblems, "; ")) + 1) & " of " & CStr(placementChecked) & "): " & placementProblems
    End If
2388     AppendLog currentFolder, currentIdentity, "placement check", 0, 0, placementReport
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
2393     Set assemblyDoc = doc
2394     On Error GoTo Failed
2395     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
2397     Set doc = component.GetModelDoc2()
2398     Require doc, "Component model is not loaded"
    ' The part's own geometry is that of its active configuration: show the one this component references first.
    stepLabel = currentIdentity & ": Exists"
2401     If configOfLabel.Exists(componentName) Then ActivateConfiguration doc, CStr(configOfLabel(componentName)), "the part configuration"
2402     Set entity = Geom(kind, x, y, z, nx, ny, nz)
2403     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
2405     Set ComponentGeom = component.GetCorrespondingEntity(entity)
2406     Require ComponentGeom, "Component entity mapping failed"
2407     Exit Function
Failed:
2409     message = "(line " & CStr(Erl) & "): " & Err.Description
2410     Set doc = assemblyDoc
2411     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
2419     If Left$(probeCandidate, 4) <> "face" Then
2420         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
2421         Exit Function
    End If
2423     Set assemblyDoc = doc
2424     On Error GoTo Failed
2425     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
2427     Set doc = component.GetModelDoc2()
2428     Require doc, "Component model is not loaded"
2429     Set edge = Geom(kind, x, y, z, nx, ny, nz)
2430     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
2432     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
2434     faces = edge.GetTwoAdjacentFaces2()
2435     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
2436     For i = LBound(faces) To UBound(faces)
2437         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
2439         normal = face.Normal
2440         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
2442         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
2443             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
2444             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
2446                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
2447                 Exit For
            End If
        End If
    Next i
2451     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
2452     Exit Function
Failed:
2454     message = "(line " & CStr(Erl) & "): " & Err.Description
2455     Set doc = assemblyDoc
2456     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
2461     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
2465     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
2471     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
2472     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
2476         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2478         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
2479         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
2480         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
2481         upper = 0#
2482         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
2484         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
2485         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
2488     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
2489     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
2499     callInputs = "cylindrical face point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    stepLabel = currentIdentity & ": GetBodies2"
2501     bodies = PartDocument(doc).GetBodies2(0, False)
2502     If Not IsEmpty(bodies) Then
2503         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
2505             entities = body.GetFaces()
2506             If Not IsEmpty(entities) Then
2507                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
2509                     closeFlag = entity.GetClosestPointOn(x, y, z)
2510                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
2512                         Set surface = entity.GetSurface()
2513                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
2515                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
2517                                 params = surface.CylinderParams
2518                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
2519                                 If length > 0 Then
2520                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
2521                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
2522                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
2523                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
2524                                     If size > 0.000000001 Then
2525                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
2526                                             count = count + 1
2527                                             Set CylinderFace = entity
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
2538     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
2543     Set assemblyDoc = doc
2544     On Error GoTo Failed
2545     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
2547     Set doc = component.GetModelDoc2()
2548     Require doc, "Component model is not loaded"
2549     Set entity = CylinderFace(x, y, z, nx, ny, nz)
2550     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
2552     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
2553     Require ComponentCylinderGeom, "Component entity mapping failed"
2554     Exit Function
Failed:
2556     message = "(line " & CStr(Erl) & "): " & Err.Description
2557     Set doc = assemblyDoc
2558     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
2567     box = component.GetBox(False, False)
2568     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
2569     If nx <> 0 Then
2570         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
2572         index = 1: sign = ny: plane = py
    Else
2574         index = 2: sign = nz: plane = pz
    End If
2576     a = sign * (box(index) - plane)
2577     b = sign * (box(index + 3) - plane)
2578     low = a: high = b
2579     If b < a Then
2580         low = b: high = a
    End If
2582     centre = (low + high) / 2
2583     If wantOutside Then
2584         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
2586         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
2588     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
2595     Set surface = entity.GetSurface()
2596     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
2598     params = surface.CylinderParams
2599     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
2600     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
2605     For Each item In values
2606         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
2612     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
2614     For Each key In components.Keys
2615         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
2617         map(CStr(key)) = CStr(component.Name2)
    Next key
2619     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
2630     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
2631         RecordMitigation "showconfiguration-already-active", False, True
2632         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
2635     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
2637     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
2638     If nowActive = configName Then
2639         If Not shown Then
2640             RecordMitigation "showconfiguration-false-but-active", True, True
2641             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
2643         Exit Sub
    End If
2645     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2654     Set configManager = doc.ConfigurationManager
2655     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
2657     existing = doc.GetConfigurationNames()
2658     If Not IsEmpty(existing) Then
2659         For Each item In existing
2660             If Len(names) > 0 Then names = names & ", "
2661             names = names & CStr(item)
2662             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
2666     Set config = configManager.ActiveConfiguration
2667     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
2669     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
2672     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
2673     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
2675     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
2677     If config.Name <> configName Then
2678         RecordMitigation "configuration-activate-after-add", True, True
2679         ActivateConfiguration doc, configName, "the new configuration"
2680         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
2682     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
2685         instance = CStr(components(CStr(item)).Name2)
2686         statuses = ""
2687         For attempt = 0 To 1
2688             If attempt = 1 Then
2689                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
2691                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
2694             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
2696             Set component = AssemblyDocument(doc).GetComponentByName(instance)
2697             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
2698             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
2700             status = component.SetSuppression2(0)
2701             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
2702             If status = swSuppressionChangeOk Then
2703                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
2704                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
2705                 Exit For
            End If
        Next attempt
2708         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
2710     wanted = master
2711     If requestedActive <> "master" Then wanted = configName
2712     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
2714     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
2716     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
2717     Set entry = CreateObject("Scripting.Dictionary")
2718     entry("kind") = "configuration"
2719     entry("master") = master
2720     entry("name") = configName
2721     entry("active") = wanted
2722     entry("targets") = targets
2723     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
2725     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2733     Set configManager = doc.ConfigurationManager
2734     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
2736     Set config = configManager.ActiveConfiguration
2737     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
2739     states = config.GetDisplayStates()
2740     If Not IsEmpty(states) Then
2741         For Each item In states
2742             If Len(names) > 0 Then names = names & ", "
2743             names = names & CStr(item)
2744             defaultState = CStr(item)
2745             count = count + 1
        Next item
    End If
2748     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
2749     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
2751     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
2753     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
2754     For Each item In targets
2755         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
2757         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
2759         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
2761             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
2763             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
2765             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
2766             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
2769     wanted = defaultState
2770     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
2772     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
2773     Set entry = CreateObject("Scripting.Dictionary")
2774     entry("kind") = "display_state"
2775     entry("default") = defaultState
2776     entry("name") = stateName
2777     entry("active") = wanted
2778     entry("targets") = targets
2779     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
2781     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
2786     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
2788     everyComponent = AssemblyDocument(model).GetComponents(True)
2789     If Not IsEmpty(everyComponent) Then
2790         For Each item In everyComponent
2791             Set component = item
    stepLabel = currentIdentity & ": Name2"
2793             Set parts(CStr(component.Name2)) = component
        Next item
    End If
2796     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
2804     existing = model.GetConfigurationNames()
2805     For Each item In existing
2806         If Len(names) > 0 Then names = names & ", "
2807         names = names & CStr(item)
2808         count = count + 1
2809         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
2811     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
2813     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
2815     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
2817     active = config.Name
2818     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
2819     Set instanceMap = entry("components")
2820     For Each item In existing
2821         ActivateConfiguration model, CStr(item), "saved configuration"
2822         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
2824         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
2826             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
2827             Set component = parts(CStr(instanceMap(label)))
2828             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
2830             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
2833     ActivateConfiguration model, active, "saved configuration (reactivating)"
2834     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
2839     Set parts = SavedComponents(model)
2840     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
2842     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
2844         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
2845         Set component = parts(CStr(instanceMap(label)))
2846         expected = swComponentVisible
2847         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
2849         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
2857     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
2859     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
2861     states = config.GetDisplayStates()
2862     For Each item In states
2863         If Len(names) > 0 Then names = names & ", "
2864         names = names & CStr(item)
2865         count = count + 1
2866         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
2868     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
2870     CheckVisibility model, entry, CStr(entry("active"))
2871     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
2873         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
2874         CheckVisibility model, entry, CStr(item)
    Next item
2876     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
2883     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
2884     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
2885     Require model, "The saved assembly could not be reopened to read its states back"
2886     On Error GoTo Failed
2887     For Each entry In stateChecks
2888         If Len(report) > 0 Then report = report & "; "
2889         If CStr(entry("kind")) = "configuration" Then
2890             report = report & ReadBackConfiguration(model, entry)
        Else
2892             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
2896     app.CloseDoc model.GetTitle()
2897     CheckSavedStates = "saved file read back: " & report
2898     Exit Function
Failed:
2900     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
2902     app.CloseDoc model.GetTitle()
2903     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
2908     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
2910     Set feature = doc.FirstFeature()
2911     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2913         If feature.GetTypeName2() = "RefPlane" Then
2914             If count = wanted Then Exit Do
2915             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2918         Set feature = feature.GetNextFeature()
    Loop
2920     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
2922     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2924     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
2925     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
2927         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
2928         Require feature, "Reference plane failed"
2929         Set feature = NewestFeature()
    End If
2931     Require feature, "Reference plane failed"
2932     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2938     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
2940     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2942     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
2943     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2945     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
2947     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
2949     doc.ClearSelection2 True
2950     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
2952     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
2953     Set WorldAxis = NewestFeature()
2954     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
2960     Set vertex = edge.GetStartVertex()
2961     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
2963     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
2965     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
2966     For i = 0 To 1
2967         Set vertex = vertices(i)
2968         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
2970         point = vertex.GetPoint()
2971         If PointDistance(point, startPoint) <= 0.0000001 Then
2972             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
2974             radii(i) = endRadius
        Else
2976             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
2979     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
2980     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
2984     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
2990     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
2991     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
2993     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
2998     ReDim result(LBound(values) To UBound(values))
2999     For i = LBound(values) To UBound(values)
3000         result(i) = CDbl(values(i))
    Next i
3002     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
3007     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3009     Set point = app.GetMathUtility().CreatePoint(coordinates)
3010     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
3012     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
3014     Set point = point.MultiplyTransform(sketchTransform)
3015     Require point, "Math point transform failed"
    ' Revisions 34.4.0 and 31.5.0 (SolidWorks 2023) both returned (0,0,0) off the XY plane.
    ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
3019     values = point.ArrayData
3020     RecordMitigation "arraydata-copy-always"
3021     If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
3022         LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
    Else
3024         LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
3035     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
3036     matrix = TransformValues(sketchTransform)
3037     If Not MatrixUsable(matrix) Then Exit Function
3038     localValues = MatrixPoint(matrix, x, y, z)
    ' All three coordinates: cvl's revision 31.5.0 W01f centre was off the profile plane (sketch z -7.9e-4 m).
3040     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2 + (localValues(2) - CDbl(values(2))) ^ 2) <= 0.000000001 Then Exit Function
3041     RecordMitigation "localpoint-arraydata-mismatch"
3042     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
3045     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
3054     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
3055     If planar Then
3056         mapped = PlaneMap(x, y, z)
3057         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
3058             RecoverLocalPoint = mapped
3059             Exit Function
        End If
    End If
3062     RecordMitigation "localpoint-zero-detected"
3063     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
3064     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
3065     If Not matrixLogged Then
3066         If IsArray(matrix) Then
3067             note = note & " matrix=" & NumberList(matrix)
        Else
3069             note = note & " matrix=unavailable"
        End If
3071         matrixLogged = True
    End If
3073     If MatrixUsable(matrix) Then
3074         localValues = MatrixPoint(matrix, x, y, z)
3075         If planar Then
3076             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
3077                 RecordMitigation "localpoint-matrix-mismatch"
3078                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
3079                 localValues = Empty
            End If
        End If
3082         If IsArray(localValues) Then
3083             RecordMitigation "localpoint-matrix"
3084             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
3085             RecoverLocalPoint = localValues
3086             Exit Function
        End If
    End If
3089     If planar Then
3090         RecordMitigation "localpoint-planemap"
3091         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
3092         RecoverLocalPoint = mapped
3093         Exit Function
    End If
3095     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
3096     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
3102     On Error GoTo Failed
3103     TransformValues = sketchTransform.ArrayData
3104     Exit Function
Failed:
3106     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
3112     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
3122     If Not IsArray(matrix) Then Exit Function
3123     first = LBound(matrix)
3124     If UBound(matrix) - first < 12 Then Exit Function
3125     For i = 0 To 12
3126         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
3128     For i = 0 To 2
3129         For j = 0 To 2
3130             dot = 0#
3131             For k = 0 To 2
3132                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
3134             expected = 0#
3135             If i = j Then expected = 1#
3136             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
3139     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
3145     first = LBound(matrix)
3146     scaleFactor = CDbl(matrix(first + 12))
3147     For j = 0 To 2
3148         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
3150     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
3155     For i = LBound(values) To UBound(values)
3156         If i > LBound(values) Then text = text & ","
3157         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
3159     NumberList = text
End Function

Private Sub BeginEntity()
3163     oldAddToDB = doc.SketchManager.AddToDB
3164     entityModeSaved = True
3165     doc.SketchManager.AddToDB = True
3166     RecordMitigation "addtodb-always"
3167     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
3171     If Not entityModeSaved Then Exit Sub
3172     doc.SketchManager.AddToDB = oldAddToDB
3173     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3179     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3181     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
3183     Set display = doc.AddDimension2(x, y, z)
3184     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
3186     Set value = display.GetDimension2(0)
3187     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
3189     value.SystemValue = size
3190     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
3197     Set equations = doc.GetEquationMgr()
3198     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
3200     index = equations.Add2(equations.GetCount(), text, True)
3201     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
3207     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
3209     text = """" & target.FullName & """ = " & rightSide
3210     AddEquation text
3211     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
3212     Set drivenDimensions(drivenCount) = target
3213     drivenExpected(drivenCount) = expected
3214     drivenLabels(drivenCount) = label & ": " & text
3215     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
3220     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
3222         measured = drivenDimensions(i).SystemValue
3223         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3231     Set feature = doc.FeatureByPositionReverse(0)
3232     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
3234         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
3236     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
3242     Set feature = doc.FirstFeature()
3243     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
3245         If feature.GetTypeName2() = wanted Then
3246             Set FindFeature = feature
3247             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
3250         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
3256     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
3257     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
3264     On Error Resume Next
    stepLabel = currentIdentity & ": CreateMassProperty2" & " " & apiInputs & " " & callInputs
3266     Set massProperty = doc.Extension.CreateMassProperty2()
3267     If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": UseSystemUnits"
3269     massProperty.UseSystemUnits = True
3270     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": AccuracyLevel"
3272     massProperty.AccuracyLevel = 2
3273     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": IncludeHiddenBodiesOrComponents"
3275     massProperty.IncludeHiddenBodiesOrComponents = True
3276     Err.Clear
    stepLabel = currentIdentity & ": Recalculate"
3278     massProperty.Recalculate
3279     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": Volume"
3281     value = CDbl(massProperty.Volume) * 1000000000#
3282     If Err.Number <> 0 Then GoTo Finish
3283     If value > 0 Then AccurateVolume = value
Finish:
3285     If Err.Number <> 0 Then failure = CleanError(Err.Description)
3286     Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
3292     bodies = SolidBodies()
3293     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
3295         properties = body.GetMassProperties(1#)
3296         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
3298     volumeBodySum = total * 1000000000#
3299     accurate = AccurateVolume(failure)
3300     volumeFailure = failure
3301     If accurate > 0 Then
3302         volumeRoute = "IMassProperty2.AccuracyLevel=2"
3303         MeasuredVolume = accurate
    Else
3305         volumeRoute = "body-sum"
3306         MeasuredVolume = volumeBodySum
    End If
3308     volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
3314     bodies = SolidBodies()
3315     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
3317         properties = body.GetMassProperties(1#)
3318         total = total + CDbl(properties(LBound(properties) + 3))
3319         For i = 0 To 2
3320             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
3323     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
3324     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
3331     direction(axisIndex) = side
3332     bodies = SolidBodies()
3333     first = True
3334     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
3336         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
3337         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
3342         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
3343         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
3349     measured = MeasuredVolume()
3350     tolerance = 0.0001 * Abs(expected)
3351     If tolerance < 0.05 Then tolerance = 0.05
3352     AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
3353     checkReport = checkReport & " volume=" & NumberList(Array(measured))
3354     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
3359     measured = MeasuredExtreme(axisIndex, side)
3360     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
3361     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
3362     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
3367     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
3368     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
3369     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
    Dim flangeFeature As Object, flangeData As Object
3375     Set feature = FindFeature("SheetMetal")
3376     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
3378     Set sheetData = feature.GetDefinition()
3379     Require sheetData, "Sheet-Metal feature data unavailable"
    ' S02j: an Edge-Flange with its own bend radius / bend allowance is what the portal reads, so it is what is checked.
3381     Set flangeFeature = FindFeature("EdgeFlange")
    stepLabel = currentIdentity & ": GetDefinition"
3383     If Not flangeFeature Is Nothing Then Set flangeData = flangeFeature.GetDefinition()
3384     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius"
    stepLabel = currentIdentity & ": BendRadius"
3388             measured = sheetData.BendRadius * 1000#
3389             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3391                 If Not flangeData.UseDefaultBendRadius Then measured = flangeData.BendRadius * 1000#
            End If
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
3395             Set allowance = sheetData.GetCustomBendAllowance()
3396             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3398                 If Not flangeData.UseDefaultBendAllowance Then Set allowance = flangeData.GetCustomBendAllowance()
            End If
3400             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
3402             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
3404             measured = allowance.KFactor
    End Select
3406     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
3407     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
3411     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
3412     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
3418     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
3420         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
3421         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
3423         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
3425         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
3428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3430     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
3431     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
3441     baseRoute = ""
3442     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
3443     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
3444     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
3446     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
3447     If Not feature Is Nothing Then
3448         baseRoute = "insert"
3449         Set BaseFlangeFeature = feature
3450         Exit Function
    End If
3452     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
3456     RecordMitigation "baseflange-doc-example", True, True
3457     PrepareBaseFlange profileFeature, kFactor, False
3458     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
3460     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
3461     If Not feature Is Nothing Then
3462         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
3464         Set sheet = FindFeature("SheetMetal")
3465         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
3467         Set sheetData = sheet.GetDefinition()
3468         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
3470         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
3472         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
3474         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
3476         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3478         sheetData.ReleaseSelectionAccess
3479         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
3480         baseRoute = "insert"
3481         Set BaseFlangeFeature = feature
3482         Exit Function
    End If
3484     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
3486     RecordMitigation "baseflange-featuredata", True, True
3487     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
3488     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3490     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
3491     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
3493     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
3495     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
3498     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
3500         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
3502         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
3505         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
3508     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
3510     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
3512     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3514     Set feature = doc.FeatureManager.CreateFeature(baseData)
3515     If Not feature Is Nothing Then
3516         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
3517         baseRoute = "featuredata"
3518         Set BaseFlangeFeature = feature
3519         Exit Function
    End If
3521     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
3522     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
3528     Set flange = FindFeature("SMBaseFlange")
3529     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
3531     Set baseFlangeData = flange.GetDefinition()
3532     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
3534     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
3535     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
3537         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
3539         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
3542         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
3544         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
3547     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3549     baseFlangeData.ReleaseSelectionAccess
3550     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
3551     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
3556     near = MeasuredExtreme(axisIndex, -side)
3557     far = MeasuredExtreme(axisIndex, side)
3558     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
3559         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
3561         BaseFlangeSide = "wrong"
    Else
3563         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
3568     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
3573     doc.EditUndo2 1
3574     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
3583     Set profileFeature = lastFeature
3584     Require profileFeature, "Base flange profileFeature sketch missing"
3585     origin = planeOffset * 1000#
3586     depth = thickness * 1000#
    ' Step 0: the recipe's side.
3588     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
3589     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
3590     If verdict = "other" Then BaseFlangeRefuse near, far, origin
3591     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
3593         RecordMitigation "baseflange-thicken-reverse", True, True
3594         BaseFlangeUndo
3595         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
3596         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
3597         If verdict = "ok" Then
3598             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
3600             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
3603             RecordMitigation "baseflange-reverse-direction", True, True
3604             BaseFlangeUndo
3605             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
3606             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
3607             If verdict = "ok" Then
3608                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
3610                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
3613                 RecordMitigation "baseflange-modify-reverse", True, True
3614                 BaseFlangeUndo
3615                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
3616                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
3617                 For Each member In Array("ReverseThickness", "ReverseDirection")
3618                     If verdict = "ok" Then Exit For
3619                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
3620                     FlipBuiltBaseFlange CStr(member), tried
3621                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
3622                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
3623                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
3624                         FlipBuiltBaseFlange CStr(member), tried
3625                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
3628                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
3629                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
3633     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
3634     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
3643     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
3645     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
3646     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3648     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3650     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
3652     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3654     Set profileSketch = doc.SketchManager.ActiveSketch
3655     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
3657     matrix = TransformValues(profileSketch.ModelToSketchTransform)
3658     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
3659     If IsArray(spanStart) Then
3660         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
3661         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
3662         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
3666         doc.ClearSelection2 True
3667         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
3669         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
3671         segments = profileSketch.GetSketchSegments()
3672         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
3673         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
3675         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
3677         Set endPoint = profileLine.GetEndPoint2()
3678         Require startPoint, "Converted flange edge has no start point"
3679         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
3681         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
3683         pb = Array(endPoint.X, endPoint.Y, 0#)
3684         count = 4
    End If
3686     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
3687     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
3688     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
3689     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
3690     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
3691     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
3692     For i = 0 To count - 2
3693         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
3694         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3696         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
3697         EndEntity
3698         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
3701     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3703     doc.SketchManager.InsertSketch True
3704     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal kFactor As Double) As Object
3708     Set flangeEdges(0) = edge
3709     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
3710     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#, kFactor)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object, flangeAllowance As Object
3718     ReDim edges(count - 1)
3719     ReDim sketches(count - 1)
3720     For i = 0 To count - 1
3721         Set edges(i) = flangeEdges(i)
3722         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3725     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
3726     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
3727     edgeList = edges
3728     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
3730     result = flangeData.AddEdges(edgeList, sketchList)
3731     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
3733     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
3735     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
3737     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
3739     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
3741     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
3743     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3745     flangeData.UseDefaultBendAllowance = (kFactor <= 0#)
3746     If kFactor > 0# Then
        ' S02j: the flange's own K-factor (ICustomBendAllowance, SetCustomBendAllowance: both in the 25.5.0 interop, SolidWorks 2017+).
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
3749         Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
3750         Require flangeAllowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
3752         flangeAllowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
3754         flangeAllowance.KFactor = kFactor
    stepLabel = currentIdentity & ": SetCustomBendAllowance"
3756         flangeData.SetCustomBendAllowance flangeAllowance
    End If
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3759     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
3761     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
3763     flangeData.UseDefaultBendRelief = (reliefMode = 0)
3764     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
3766         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
3768         flangeData.UseReliefRatio = (reliefMode = 1)
3769         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
3771             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
3774             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
3776             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
3780     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
3781     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " k_factor=" & NumberList(Array(kFactor)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3783     Set feature = doc.FeatureManager.CreateFeature(flangeData)
3784     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
3786     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
3787     If radius > 0# Or kFactor > 0# Then FlangeBendReadBack feature, radius, kFactor
3788     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
3789         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
3791     Set FlangeFeature = feature
End Function

Private Sub FlangeBendReadBack(ByVal feature As Object, ByVal radius As Double, ByVal kFactor As Double)
    ' S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck.
    Dim readData As Object, readAllowance As Object, readText As String, readFailures As String, readK As Double
    stepLabel = currentIdentity & ": GetDefinition"
3798     Set readData = feature.GetDefinition()
3799     Require readData, "Edge flange feature data unavailable for the bend read-back"
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3801     readText = "edge flange bend read-back: UseDefaultBendRadius=" & CStr(readData.UseDefaultBendRadius) & " BendRadius(mm)=" & NumberList(Array(readData.BendRadius * 1000#))
3802     If radius > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
3804         If readData.UseDefaultBendRadius Or Abs(readData.BendRadius - radius) > 0.0000001 Then readFailures = readFailures & " bend radius " & NumberList(Array(readData.BendRadius * 1000#)) & " mm (default " & CStr(readData.UseDefaultBendRadius) & "), wanted " & NumberList(Array(radius * 1000#))
    End If
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
3807     Set readAllowance = readData.GetCustomBendAllowance()
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3809     readText = readText & "; UseDefaultBendAllowance=" & CStr(readData.UseDefaultBendAllowance)
3810     If readAllowance Is Nothing Then
3811         readText = readText & " allowance=unavailable"
    Else
    stepLabel = currentIdentity & ": KFactor"
3814         readK = readAllowance.KFactor
    stepLabel = currentIdentity & ": Type"
3816         readText = readText & " allowance type=" & CStr(readAllowance.Type) & " KFactor=" & NumberList(Array(readK))
    End If
3818     If kFactor > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
3820         If readData.UseDefaultBendAllowance Or readAllowance Is Nothing Then
3821             readFailures = readFailures & " K-factor from the default allowance, wanted " & NumberList(Array(kFactor))
        ElseIf readAllowance.Type <> swBendAllowanceKFactor Or Abs(readK - kFactor) > 0.000001 Then
    stepLabel = currentIdentity & ": Type"
3824             readFailures = readFailures & " K-factor " & NumberList(Array(readK)) & " type " & CStr(readAllowance.Type) & ", wanted " & NumberList(Array(kFactor))
        End If
    End If
3827     AppendLog currentFolder, currentIdentity, "option", 0, 0, readText
3828     If Len(readFailures) > 0 Then Err.Raise 5, , "The flange kept" & readFailures & ": " & readText
End Sub

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
3834     If reliefType = swCornerCircularRelief Then
3835         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
3837         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
3839         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
3841         kept = cornerItem.SlotLength
    Else
3843         Exit Sub
    End If
3845     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
3852     lengthMode = probeCandidate
3853     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
3854     MultiEdgeLength = height
3855     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
3856     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
3857     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
3867     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
3869     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3871     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
3872     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
3874     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
3876     reliefError = cornerData.CollectAllCorners(reliefType, corners)
3877     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
3881         RecordMitigation "corner-relief-body-scope", True, True
3882         bodyList = SolidBodies()
3883         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
3884         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
3886         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
3888         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
3889         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
3890         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
3891         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
3893         reliefError = cornerData.CollectAllCorners(reliefType, corners)
3894         If reliefError = swCornerReliefError_InvalidBody Then
3895             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
3897             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
3898             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
3900             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
3902         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
3904     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
3905     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
3906     For index = LBound(corners) To UBound(corners)
3907         Set cornerItem = corners(index)
3908         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
3910             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
3912             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
3914             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
3919     For index = LBound(corners) To UBound(corners)
3920         Set cornerItem = corners(index)
3921         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3924     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
3925     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
3926     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
3936     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3938     b = edge.GetEndVertex().GetPoint()
3939     length = PointDistance(a, b)
3940     If kind = "width" Then
3941         If PointDistance(corner, b) < 0.000000001 Then
3942             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
3944             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
3946         startAt = firstValue: endAt = firstValue + secondValue
    Else
3948         k = 0
3949         For i = 1 To 2
3950             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
3952         If b(k) < a(k) Then
3953             swap = a: a = b: b = swap
        End If
3955         startAt = firstValue: endAt = length - secondValue
    End If
3957     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
3958     For i = 0 To 2
3959         unit(i) = (b(i) - a(i)) / length
3960         startPoint(i) = a(i) + unit(i) * startAt
3961         endPoint(i) = a(i) + unit(i) * endAt
    Next i
3963     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
3970     first = LBound(matrix)
3971     du = pb(0) - pa(0): dv = pb(1) - pa(1)
3972     length = Sqr(du * du + dv * dv)
3973     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
3974     nu = -dv / length: nv = du / length
3975     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
3976     If component * side < 0 Then
3977         nu = -nu: nv = -nv: component = -component
    End If
3979     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
3980     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
3991     candidate = probeCandidate
3992     If Len(candidate) = 0 Then candidate = "reverse-false"
3993     reverseSide = (Right$(candidate, 12) = "reverse-true")
3994     before = MeasuredExtreme(hemAxis, 1)
3995     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
3996     target(0) = x: target(1) = y: target(2) = z
3997     If Left$(candidate, 15) = "edge-other-face" Then
3998         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
4001     doc.ClearSelection2 True
4002     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
4003     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
4005     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
4006     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
4008     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
4009     after = MeasuredExtreme(hemAxis, 1)
4010     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
4011     added = volumeAfter - volumeBefore
4012     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
4013     If added < 0.001 Then
4014         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
4015         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
4017     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
4018     middle = before - thickness * 1000# / 2#
4019     delta = centroid - middle
4020     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
4021     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
4022     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
4023     probeNote = noteText
4024     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
4029     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
4030     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
4031         RecordMitigation "hem-edge-at-flange-top", False, True
4032         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
4037     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
4047     matrix = view.ModelToViewTransform.ArrayData
4048     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
4049     first = LBound(matrix)
4050     For i = 0 To 5
4051         ones = 0
4052         zeros = 0
4053         For j = 0 To 2
4054             If i < 3 Then
4055                 value = CDbl(matrix(first + 3 * i + j))
            Else
4057                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
4059             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
4060             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
4062         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
4064     For i = 0 To 2
4065         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
4072     first = LBound(matrix)
4073     For j = 0 To 2
4074         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
4076     For i = 0 To 2
4077         For j = 0 To 2
4078             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4081     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
4085     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
4093     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
4098     For i = 0 To 2
4099         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
4101     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
4107     stored = record(key)
4108     If convert = 0 Then
4109         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
4111         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
4122     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
4124     matrix = view.ModelToViewTransform.ArrayData
4125     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
4127     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
4128     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
4129     Set found = New Collection
4130     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
4132         Set curve = entity.GetCurve()
4133         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
4135             If curve.IsLine() Then
4136                 Set record = CreateObject("Scripting.Dictionary")
4137                 record("kind") = "line"
4138                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
4140                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
4142                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
4144                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
4147                 parameters = curve.CircleParams
4148                 Set record = CreateObject("Scripting.Dictionary")
4149                 record("kind") = "circle"
4150                 Set record("entity") = entity
4151                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
4153                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
4158     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
4159     chosen = -1
4160     For convert = 0 To 1
4161         ok = True
4162         For Each record In found
4163             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
4164             If record("kind") = "line" Then
4165                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
4168         If ok Then
4169             chosen = convert
4170             Exit For
        End If
    Next convert
4173     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
4174     spaceName = IIf(chosen = 0, "model", "view")
4175     For Each record In found
4176         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
4177         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
4179     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
4185     For Each record In records
4186         If record("kind") = "line" Then
4187             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
4188                 Set PlanSingle = record
4189                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
4198     For Each record In records
4199         If record("kind") = "circle" Then
4200             If NearFlat(record("a"), point) Then
4201                 Set PlanReference = record
4202                 Exit Function
            End If
        End If
    Next record
4206     For Each record In records
4207         If record("kind") = "line" Then
4208             a = record("a")
4209             b = record("b")
4210             runX = b(0) - a(0)
4211             runY = b(1) - a(1)
4212             size = Sqr(runX * runX + runY * runY)
4213             If size > 0.000000001 Then
4214                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
4215                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
4216                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
4217                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
4218                         Set PlanReference = record
4219                         Exit Function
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
4231     dx = second(0) - first(0)
4232     dy = second(1) - first(1)
4233     length = Sqr(dx * dx + dy * dy)
4234     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
4235     Set lineRecord = PlanSingle(records, first, second)
4236     If Not lineRecord Is Nothing Then
4237         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
4239         DimensionPlan.Add lineRecord
4240         Exit Function
    End If
4242     Set one = PlanReference(records, first, dx / length, dy / length)
4243     Set two = PlanReference(records, second, dx / length, dy / length)
4244     If one Is Nothing Or two Is Nothing Then Exit Function
4245     If one Is two Then Exit Function
4246     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
4248     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
4250     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
4254     On Error GoTo Failed
4255     Pick entity, appendSelection, 0
4256     TryPick = True
4257     Exit Function
Failed:
4259     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
4266     doc.ClearSelection2 True
4267     If source Is Nothing Then
4268         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
4270         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
4273         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4275         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
4277         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
4279     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
4281     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
4283     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
4284         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
4286         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
4288         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
4290         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
4291         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
4293     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
4299     For Each record In plan
4300         If Len(kinds) > 0 Then kinds = kinds & "+"
4301         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
4304     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
4306     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
4308     doc.ClearSelection2 True
4309     Set pickView = view
4310     i = 0
4311     For Each record In plan
4312         If Not TryPick(record("entity"), i > 0) Then
4313             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
4315             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
4316             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
4318         i = i + 1
    Next record
4320     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4322     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
4324     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
4326     Set display = doc.AddDimension2(textX, textY, 0#)
4327     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
4329     Set dimensionValue = display.GetDimension2(0)
4330     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
4332     measured = dimensionValue.SystemValue / 0.001
4333     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
4335     doc.ClearSelection2 True
4336     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
4342     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
4344     Set view = drawingInterface.GetFirstView()
4345     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
4347         Set display = view.GetFirstDisplayDimension5()
4348         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
4350             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
4351             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
4353             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
4355             If seen.Exists(key) Then
4356                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
4359                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
4362             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
4365         Set view = view.GetNextView()
    Loop
4367     For i = LBound(expected) To UBound(expected)
4368         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
4370         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
4371         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
4373             seen.Remove key
        Else
4375             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
4379     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
4380     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
4391     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
4393     Set sheetObject = drawingInterface.GetCurrentSheet()
4394     Require sheetObject, "The new drawing has no current sheet"
4395     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
4397     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
4398     labels = Array("base", "vertical", "beside")
4399     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
4400     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
4401     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
4402     For k = 0 To 2
4403         Set activeView = views(k)
4404         axes(k) = ViewDrop(activeView)
4405         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
4407         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
4409     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
4410     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
4411     ReDim expected(UBound(dims))
4412     For index = 0 To UBound(dims)
4413         dimensionItem = dims(index)
4414         expected(index) = CDbl(dimensionItem(0))
4415         chosenView = -1
4416         For k = 0 To 2
4417             If Not cacheDone(k) Then
4418                 Set activeView = views(k)
4419                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
4420                 cacheDone(k) = True
            End If
4422             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
4423             If Not plan Is Nothing Then
4424                 chosenView = k
4425                 Exit For
            End If
        Next k
4428         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
4429         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
4431         outline = activeView.GetOutline()
4432         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
4433         text = ""
    stepLabel = currentIdentity & ": Count"
4435         For k = 0 To plan.Count - 1
4436             If k > 0 Then text = text & " + "
4437             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
4440         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
4442     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
4449     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
4451     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
4452     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
4454     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
4455     If Err.Number = 0 Then SaveFile path
4456     failureNumber = Err.Number
4457     failure = Err.Description
4458     failingStep = stepLabel
4459     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
4461     app.SetUserPreferenceIntegerValue swDxfVersion, previous
4462     stepLabel = failingStep
4463     On Error GoTo 0
4464     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
4465     stepLabel = currentIdentity & ": DXF file check"
4466     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
4468     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
4470     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
4472     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
4477     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
4478     Set BreakCornerFeature = NewestFeature()
4479     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
4481     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
4487     Set FoldedFlatPattern = FindFeature("FlatPattern")
4488     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
4490     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
4491     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
4492     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
4504     along = distance: across = distance * Tan(angle)
4505     If wantFlipped Then
4506         wanted = across: other = along
    Else
4508         wanted = along: other = across
    End If
4510     flipBit = wantFlipped
4511     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
4513         doc.ClearSelection2 True
4514         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
4515         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4517         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
4518         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
4519         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
4521         closeFlag = face.GetClosestPointOn(ex, ey, ez)
4522         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
4523         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
4524         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
4525         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
4527         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4529         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
4531         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
4532         flipBit = Not flipBit
    Next attempt
4534     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
4535     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
4542     RecordMitigation "fillet3-variable-doc-example", True, True
4543     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4545     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
4547         doc.ClearSelection2 True
4548         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
4551     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
4552     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
4563     RecordMitigation "fillet-variable-featuredata", True, True
4564     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
4565     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
4566     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
4568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4570     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
4571     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
4573     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
4574     Set edgeArray(0) = edge
4575     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
4577     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
4579     count = filletData.FilletItemsCount
4580     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
4582         RecordMitigation "fillet-variable-access-selections", True, True
4583         firstCount = count
4584         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
4585         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
4587         accessed = filletData.AccessSelections(doc, Nothing)
4588         failureNumber = Err.Number
4589         failure = Err.Description
4590         Err.Clear
4591         On Error GoTo 0
4592         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
4596             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
4597             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
4599         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
4601         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
4603         count = filletData.FilletItemsCount
4604         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
4606             If accessed Then filletData.ReleaseSelectionAccess
4607             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
4609         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
4612     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
4614     Set ends(1) = edge.GetEndVertex()
4615     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
4617         Set filletItem = filletData.GetFilletItemAtIndex(index)
4618         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
4619         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
4621         point = filletItem.GetPoint()
4622         failure = Err.Description
4623         If Err.Number <> 0 Then point = Empty
4624         Err.Clear
4625         On Error GoTo 0
4626         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
4627         matched = -1
4628         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
4630             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
4632         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
4633         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
4634         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
4636         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
4639     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4641     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
4642     If VariableFilletFeatureData Is Nothing Then
4643         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
4645         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
4651     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
4656     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
4657     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
4663     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4665     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
4666     If Err.Number <> 0 Then
4667         Err.Clear
4668         SelectionDetail = "sel=?"
4669         Exit Function
    End If
4671     For i = 1 To total
4672         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
4674         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
4683         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
4685         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
4687     Err.Clear
4688     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
4694     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
4696     point = vertex.GetPoint()
4697     If Err.Number <> 0 Or Not IsArray(point) Then
4698         Err.Clear
4699         VertexText = "?"
4700         Exit Function
    End If
4702     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
4708     ItemKind = "?"
4709     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
4711     found = target.GetPoint()
4712     If Err.Number = 0 Then
4713         ItemKind = "V"
4714         Exit Function
    End If
4716     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
4718     Set found = target.GetCurve()
4719     If Err.Number = 0 Then ItemKind = "E"
4720     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
4726     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4728     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
4729     If Err.Number <> 0 Or filletData Is Nothing Then
4730         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
4731         Err.Clear
4732         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
4735     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
4737     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
4739     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
4741     text = text & " n1=" & CStr(filletData.FilletItemsCount)
4742     Set edgeArray(0) = edge
4743     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
4745     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
4747     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
4749     Set item = filletData.GetFilletItemAtIndex(0)
4750     If item Is Nothing Then
4751         text = text & " item0=none"
    Else
4753         text = text & " item0=" & ItemKind(item)
    End If
4755     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
4756     Err.Clear
4757     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
4762     If Len(steps) > 0 Then steps = steps & " "
4763     If Err.Number <> 0 Then
4764         steps = steps & label & "=ERR"
    Else
4766         steps = steps & label & "=ok"
    End If
4768     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
4777     On Error Resume Next
4778     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4780     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
4781     If Err.Number <> 0 Or varFilletData Is Nothing Then
4782         NoteAdd "def=none " & Left$(Err.Description, 40)
4783         Err.Clear
4784         Exit Function
    End If
4786     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
4788     count = varFilletData.FilletEdgeCount
4789     steps = "ne=" & CStr(count)
4790     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
4792     varFilletData.DefaultRadius = startRadius
4793     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
4795     varFilletData.SetRadius vertex0, startRadius
4796     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
4798     varFilletData.SetRadius vertex1, endRadius
4799     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
4801     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
4803     radius1 = varFilletData.GetRadius(vertex1) * 1000#
4804     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
4805     Err.Clear
4806     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4808     Set created = doc.FeatureManager.CreateFeature(varFilletData)
4809     If Err.Number <> 0 Then
4810         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
4811         Err.Clear
4812         Exit Function
    End If
4814     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
4820     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
4822     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
4824     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4826     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
4827     If Err.Number <> 0 Then
4828         FilletControlPoint = "ERR"
    Else
4830         FilletControlPoint = YesNo(picked)
    End If
4832     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
4842     chosen = probeCandidate
4843     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
4844     middle = (startRadius + endRadius) / 2#
4845     options = 1 Or 4 Or 64 Or 128
4846     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
4847     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
4849     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
4851     Set vertices(1) = edge.GetEndVertex()
4852     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
4853     beforeName = NewestName()
4854     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
4856     doc.ClearSelection2 True
4857     Pick edge, False, 1
4858     If chosen = "createfeature-varfillet-data" Then
4859         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
4861         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
4862         NoteAdd "before call " & SelectionDetail()
4863         pairZero(0) = 0#: pairZero(1) = 0#
4864         zeroPair = pairZero
4865         oneZero(0) = 0#
4866         zeroOne = oneZero
4867         onePoint(0) = middle
4868         pointRadius = onePoint
4869         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
4872                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
4875                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
4878                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
4880                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
4883     If Not feature Is Nothing Then returnText = "feature"
4884     NoteAdd "ret=" & returnText
4885     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
4887         Set newest = NewestFeature()
4888         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
4890             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
4892                 NoteAdd "newest=" & newest.Name
4893                 Set feature = newest
            End If
        End If
    End If
4897     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
4901     If value Then
4902         YesNo = "True"
    Else
4904         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4913     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4915     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4917     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
4918     If selected Or after = before + 1 Then
4919         If Not selected Then
4920             RecordMitigation "feature-select2-false-but-selected", True, True
4921             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
4923         Exit Sub
    End If
4925     If Len(byNameType) > 0 Then
4926         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4928         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4930         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
4931             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
4932             Exit Sub
        End If
    End If
4935     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
4941     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
4942     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4944         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4946         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4948         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
4949         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
4950         If grew = 1 Then
4951             If i > 0 Then
4952                 RecordMitigation "start-point-select-type", True, True
4953                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
4955             SelectStartPoint = CStr(kinds(i))
4956             Exit Function
        End If
    Next i
4959     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
4965     If candidate Is Nothing Then
4966         Set made = NewestFeature()
    Else
4968         Set made = candidate
    End If
4970     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
4972     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
4974     shown = made.Name
4975     For Each piece In Split(LCase$(wanted), "|")
4976         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
4978     If shown = beforeName Or Not found Then
4979         stepLabel = currentIdentity & ": " & apiName
4980         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
4982     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
4987     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
4989     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
4993     If returned Then Exit Sub
4994     RecordMitigation "variable-helix-call-returned-false", False, True
4995     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
5003     Set helixData = helix.GetDefinition()
5004     If helixData Is Nothing Then
5005         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
5006         Exit Sub
    End If
5008     pitchCount = "n/a"
5009     If wantVariable Then
5010         pitchCount = "unreadable"
5011         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
5013         pitchCount = CStr(helixData.PitchCount)
5014         If Err.Number <> 0 Then pitchCount = "unreadable"
5015         Err.Clear
5016         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
5019     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
5021     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
5026     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
5027     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
5029         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
5031     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
5033         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
5035     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
5037         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
5039     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
5040     If wantVariable And IsNumeric(pitchCount) Then
5041         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
5043     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
5050     doc.ClearSelection2 True
5051     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
5052     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
5054     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
5055     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
5056     HelixReadBack made, expected, label, False, 0
5057     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
5066     chosen = probeCandidate
5067     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
5068     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
5070     doc.ClearSelection2 True
5071     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
5073         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5075         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
5077         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
5079     beforeName = NewestName()
5080     probeNote = ""
5081     NoteAdd chosen & ": Helixdef " & CStr(defined)
5082     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
5083     If Len(returns) > 0 Then returns = returns & " "
5084     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
5085     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
5087         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
5089         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
5091     For i = 1 To (UBound(regions) + 1) \ 3 - 1
5092         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
5093         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
5095     NoteAdd returns
5096     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
5097     editing = "?"
5098     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
5100     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
5101     Err.Clear
5102     On Error GoTo 0
5103     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
5105     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
5106     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
5107     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
5108     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
5109     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
5114     If failed Then
5115         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
5117         HelixReturnText = "-"
    ElseIf CBool(returned) Then
5119         HelixReturnText = "T"
    Else
5121         HelixReturnText = "F"
5122         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
5128     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
5130     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
5131     failed = (Err.Number <> 0)
5132     Err.Clear
5133     On Error GoTo 0
5134     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
5139     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
5141     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
5142     failed = (Err.Number <> 0)
5143     Err.Clear
5144     On Error GoTo 0
5145     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
5150     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
5152     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
5153     failed = (Err.Number <> 0)
5154     Err.Clear
5155     On Error GoTo 0
5156     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
5161     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
5163     returned = doc.ForceRebuild3(True)
5164     failed = (Err.Number <> 0)
5165     Err.Clear
5166     On Error GoTo 0
5167     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
5172     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
5181     Set reference = curveFeature.GetSpecificFeature2()
5182     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
5184     Set firstEdge = reference.GetFirstSegment()
5185     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
5187     Set curveObject = firstEdge.GetCurve()
5188     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
5190     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
5192     values = curveObject.Evaluate2(startParameter, 1)
5193     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
5194     first = LBound(values)
5195     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
5196     For i = 0 To 2
5197         helixStart(i) = CDbl(values(first + i))
5198         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
5200     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
5201     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
5202     For i = 0 To 2
5203         helixTangent(i) = helixTangent(i) / length
    Next i
5205     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
5212     Set reference = curveFeature.GetSpecificFeature2()
5213     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
5215     Set edge = reference.GetFirstSegment()
5216     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
5217     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
5219         count = reference.GetSegmentCount()
5220         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
5222             Set edge = reference.GetNextSegment()
5223             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
5226     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
5233     helixEndKnown = False
5234     On Error GoTo Unavailable
5235     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
5237     Set curveObject = lastEdge.GetCurve()
5238     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
5240     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
5242     values = curveObject.Evaluate2(endParameter, 1)
5243     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
5244     first = LBound(values)
5245     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
5246     For i = 0 To 2
5247         helixEnd(i) = CDbl(values(first + i))
5248         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
5250     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
5251     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
5252     For i = 0 To 2
5253         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
5255     helixEndKnown = True
5256     Exit Sub
Unavailable:
5258     helixEndKnown = False
5259     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
5266     Set edge = CurveEdge(curveFeature, wantEnd)
5267     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
5269         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
5272         Set vertex = edge.GetStartVertex()
    End If
5274     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
5276     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
5278     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5280     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
5282     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5284     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
5285     If wantEnd Then
5286         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
5288         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
5296     If PlaneHas("path-by-name") Then
5297         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
5299         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5302     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
5303     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
5305         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5307         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
5308         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
5311         Set reference = curveFeature.GetSpecificFeature2()
5312         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
5314         count = reference.GetSegmentCount()
5315         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
5317         Set edge = reference.GetFirstSegment()
5318         For i = 1 To count
5319             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
5321             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
5323             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
5325             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
5327             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5330         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
5331         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
5333         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
5342     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5344         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
5346     SelectSweepPath curveFeature
5347     If PlaneHas("circular-profile") Then
5348         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
5350         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
5353         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
5354         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
5356         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
5358         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
5360         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
5362         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
5364         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
5366         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5369         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
5371     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
5372         DiagEndFaces
5373         NoteProbe
    End If
5375     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
5381     baseName = itemName
5382     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
5383     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
5388     PlaneBase = ""
5389     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
5390     PlaneBase = probeCandidate
5391     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
5396     PlaneHas = False
5397     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
5402     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
5407     For i = LBound(values) To UBound(values)
5408         If i > LBound(values) Then text = text & ","
5409         text = text & NoteNumber(CDbl(values(i)))
    Next i
5411     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
5417     first = LBound(matrix)
5418     scaleFactor = CDbl(matrix(first + 12))
5419     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
5420     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
5421     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
5422     For i = 0 To 2
5423         For j = 0 To 2
5424             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
5427     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
5431     diagLengthKnown = False
5432     diagLength = 0#
5433     diagEdges = 0
5434     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
5435     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
5443     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
5444     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
5445     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
5446     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
5447     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
5448     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
5449     text = text & " pierce=" & diagPierceText
5450     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
5457     diagLengthKnown = False
5458     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
5460     Set reference = curveFeature.GetSpecificFeature2()
5461     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
5463     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
5465     Set edge = reference.GetFirstSegment()
5466     For i = 1 To edgeCount
5467         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
5469         Set curve = edge.GetCurve()
5470         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
5472         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
5474         total = total + curve.GetLength3(lowParameter, highParameter)
5475         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
5477         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
5479     diagLength = total * 1000#
5480     diagEdges = edgeCount
5481     diagLengthKnown = True
5482     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
5484     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
5491     diagCentreText = ""
5492     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
5494     Set centrePoint = circleSegment.GetCenterPoint2()
5495     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
5497     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
5499     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
5501     sz = centrePoint.Z
5502     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
5504     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
5505     If Err.Number <> 0 Then GoTo Finish
5506     If Not MatrixUsable(matrix) Then GoTo Finish
5507     model = MatrixInversePoint(matrix, sx, sy, sz)
5508     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
5509     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
5511     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
5517     diagFacesText = ""
5518     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
5520     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
5521     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
5522     For i = LBound(bodies) To UBound(bodies)
5523         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
5525         faces = body.GetFaces()
5526         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
5527         For j = LBound(faces) To UBound(faces)
5528             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
5530             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
5532                 box = face.GetBox()
5533                 If Err.Number = 0 And IsArray(box) Then
5534                     first = LBound(box)
5535                     count = count + 1
5536                     If count <= 3 Then
5537                         If Len(text) > 0 Then text = text & ";"
5538                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
5541                 Err.Clear
            End If
5543             Err.Clear
        Next j
    Next i
5546     diagFacesText = text
5547     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
5549     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
5554     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5561     doc.SketchManager.Insert3DSketch True
5562     callInputs = "coordinates(m)=" & NumberList(Array(x, y, z))
5563     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
5565     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
5566     EndEntity
5567     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5569     doc.SketchManager.Insert3DSketch True
5570     Set sketchFeature = NewestFeature()
5571     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5573     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
5575     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5577     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
5579     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
5587     DiagReset
5588     CurveStart curveFeature
5589     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
5590     note = ""
5591     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
5592     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
5594     CurveEnd curveFeature
5595     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
5596     DiagCurveLength curveFeature
5597     chosen = PlaneBase()
5598     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
5600     doc.ClearSelection2 True
5601     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
5602     first = swRefPlaneReferenceConstraint_Perpendicular
5603     second = swRefPlaneReferenceConstraint_Coincident
5604     If chosen = "origin-on-curve" Then
5605         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
5606         second = 0
5607         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
5609         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
5611         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
5613         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
5615     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
5616     NoteProbe
5617     summary = SelectionSummary()
5618     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
5620     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
5621     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
5622     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
5627     If helixStartKnown Then
5628         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
5630         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
5638     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
5640     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
5641     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
5642     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
5643     first = LBound(matrix)
5644     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
5645     If dotValue > 1# Then dotValue = 1#
5646     If dotValue < 0.000000000001 Then
5647         angle = 1.5707963267949
    Else
5649         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
5651     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
5653     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
5654     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
5655     NoteProbe
5656     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
5659         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
5660         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
5661         If dotValue > 1# Then dotValue = 1#
5662         If dotValue < 0.000000000001 Then
5663             farAngle = 1.5707963267949
        Else
5665             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
5667         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
5669         If Abs(CDbl(farValues(2))) <= 0.000001 Then
5670             RecordMitigation "profile-plane-through-curve-end", True, True
5671             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
5672             For i = 0 To 2
5673                 helixStart(i) = helixEnd(i)
5674                 helixTangent(i) = helixEndTangent(i)
            Next i
5676             localValues = farValues
5677             angle = farAngle
5678             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
5681     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
5682     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
5688     doc.ClearSelection2 True
5689     sketchPlane = "on_plane"
5690     Require planeFeature, "Profile plane was not built"
5691     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5693     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
5695     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
5700     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
5701     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
5702     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
5709     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
5711         diagPierceText = "off"
5712         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
5713         Exit Sub
    End If
5715     diagPierceText = "on"
5716     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
5718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
5720     Set centrePoint = circleSegment.GetCenterPoint2()
5721     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
5723     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
5725     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
5727     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5729     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
5731     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
5732     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
5734     doc.SketchAddConstraints "sgATPIERCE"
5735     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
5736     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
5738     doc.ClearSelection2 True
5739     Exit Sub
Skipped:
5741     reason = Err.Description
5742     On Error Resume Next
5743     RecordMitigation "pierce-relation-skipped", True, True
5744     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
5745     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
5747     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
5751     Select Case index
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
5908     Select Case index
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
        Case 123: Unsupported = ""
        Case 124: Unsupported = ""
        Case 125: Unsupported = ""
        Case 126: Unsupported = ""
        Case 127: Unsupported = ""
        Case 128: Unsupported = ""
        Case 129: Unsupported = ""
        Case 130: Unsupported = ""
        Case 131: Unsupported = ""
        Case 132: Unsupported = ""
        Case 133: Unsupported = ""
        Case 134: Unsupported = ""
        Case 135: Unsupported = ""
        Case 136: Unsupported = ""
        Case 137: Unsupported = ""
        Case 138: Unsupported = ""
        Case 139: Unsupported = ""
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
        Case 150: Unsupported = ""
        Case 151: Unsupported = ""
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
6065     Select Case index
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
6077     Select Case index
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
6234     checkFailures = ""
6235     checkReport = ""
6236     Select Case index
        Case 0
6238             ExpectVolume 6000.0#
6239             ExpectBound 0, -1, -10.0#
6240             ExpectBound 1, -1, -15.0#
6241             ExpectBound 2, -1, 0.0#
6242             ExpectBound 0, 1, 10.0#
6243             ExpectBound 1, 1, 15.0#
6244             ExpectBound 2, 1, 10.0#
        Case 1
6246             ExpectVolume 7200.0#
6247             ExpectBound 0, -1, -10.0#
6248             ExpectBound 1, -1, -15.0#
6249             ExpectBound 2, -1, 0.0#
6250             ExpectBound 0, 1, 10.0#
6251             ExpectBound 1, 1, 15.0#
6252             ExpectBound 2, 1, 12.0#
        Case 2
6254             ExpectVolume 62831.85#
6255             ExpectBound 0, -1, -30.0#
6256             ExpectBound 1, -1, -30.0#
6257             ExpectBound 2, -1, 0.0#
6258             ExpectBound 0, 1, 30.0#
6259             ExpectBound 1, 1, 30.0#
6260             ExpectBound 2, 1, 40.0#
        Case 3
6262             ExpectVolume 47123.89#
6263             ExpectBound 2, -1, 0.0#
6264             ExpectBound 2, 1, 40.0#
        Case 4
6266             ExpectVolume 5803.65#
6267             ExpectBound 0, -1, -10.0#
6268             ExpectBound 1, -1, -15.0#
6269             ExpectBound 2, -1, 0.0#
6270             ExpectBound 0, 1, 10.0#
6271             ExpectBound 1, 1, 15.0#
6272             ExpectBound 2, 1, 10.0#
        Case 5
6274             ExpectVolume 5671.7#
6275             ExpectBound 0, -1, -10.0#
6276             ExpectBound 1, -1, -15.0#
6277             ExpectBound 2, -1, 0.0#
6278             ExpectBound 0, 1, 10.0#
6279             ExpectBound 1, 1, 15.0#
6280             ExpectBound 2, 1, 10.0#
        Case 6
6282             ExpectVolume 5991.42#
6283             ExpectBound 0, -1, -10.0#
6284             ExpectBound 1, -1, -15.0#
6285             ExpectBound 2, -1, 0.0#
6286             ExpectBound 0, 1, 10.0#
6287             ExpectBound 1, 1, 15.0#
6288             ExpectBound 2, 1, 10.0#
        Case 7
6290             ExpectVolume 5980.69#
6291             ExpectBound 0, -1, -10.0#
6292             ExpectBound 1, -1, -15.0#
6293             ExpectBound 2, -1, 0.0#
6294             ExpectBound 0, 1, 10.0#
6295             ExpectBound 1, 1, 15.0#
6296             ExpectBound 2, 1, 10.0#
        Case 8
6298             ExpectVolume 5982.83#
6299             ExpectBound 0, -1, -10.0#
6300             ExpectBound 1, -1, -15.0#
6301             ExpectBound 2, -1, 0.0#
6302             ExpectBound 0, 1, 10.0#
6303             ExpectBound 1, 1, 15.0#
6304             ExpectBound 2, 1, 10.0#
        Case 9
6306             ExpectBound 0, -1, -10.0#
6307             ExpectBound 1, -1, -15.0#
6308             ExpectBound 2, -1, 0.0#
6309             ExpectBound 0, 1, 10.0#
6310             ExpectBound 1, 1, 15.0#
6311             ExpectBound 2, 1, 10.0#
        Case 10
6313             ExpectBound 0, -1, -10.0#
6314             ExpectBound 1, -1, -15.0#
6315             ExpectBound 2, -1, 0.0#
6316             ExpectBound 0, 1, 10.0#
6317             ExpectBound 1, 1, 15.0#
6318             ExpectBound 2, 1, 10.0#
        Case 11
6320             ExpectVolume 5990.0#
6321             ExpectBound 0, -1, -10.0#
6322             ExpectBound 1, -1, -15.0#
6323             ExpectBound 2, -1, 0.0#
6324             ExpectBound 0, 1, 10.0#
6325             ExpectBound 1, 1, 15.0#
6326             ExpectBound 2, 1, 10.0#
        Case 12
6328             ExpectVolume 5977.5#
6329             ExpectBound 0, -1, -10.0#
6330             ExpectBound 1, -1, -15.0#
6331             ExpectBound 2, -1, 0.0#
6332             ExpectBound 0, 1, 10.0#
6333             ExpectBound 1, 1, 15.0#
6334             ExpectBound 2, 1, 10.0#
        Case 13
6336             ExpectVolume 5980.0#
6337             ExpectBound 0, -1, -10.0#
6338             ExpectBound 1, -1, -15.0#
6339             ExpectBound 2, -1, 0.0#
6340             ExpectBound 0, 1, 10.0#
6341             ExpectBound 1, 1, 15.0#
6342             ExpectBound 2, 1, 10.0#
        Case 14
6344             ExpectVolume 5980.0#
6345             ExpectBound 0, -1, -10.0#
6346             ExpectBound 1, -1, -15.0#
6347             ExpectBound 2, -1, 0.0#
6348             ExpectBound 0, 1, 10.0#
6349             ExpectBound 1, 1, 15.0#
6350             ExpectBound 2, 1, 10.0#
        Case 15
6352             ExpectVolume 5976.91#
6353             ExpectBound 0, -1, -10.0#
6354             ExpectBound 1, -1, -15.0#
6355             ExpectBound 2, -1, 0.0#
6356             ExpectBound 0, 1, 10.0#
6357             ExpectBound 1, 1, 15.0#
6358             ExpectBound 2, 1, 10.0#
        Case 16
6360             ExpectVolume 5976.91#
6361             ExpectBound 0, -1, -10.0#
6362             ExpectBound 1, -1, -15.0#
6363             ExpectBound 2, -1, 0.0#
6364             ExpectBound 0, 1, 10.0#
6365             ExpectBound 1, 1, 15.0#
6366             ExpectBound 2, 1, 10.0#
        Case 17
6368             ExpectVolume 2098.5#
6369             ExpectBound 0, -1, -10.0#
6370             ExpectBound 1, -1, -15.0#
6371             ExpectBound 2, -1, 0.0#
6372             ExpectBound 0, 1, 10.0#
6373             ExpectBound 1, 1, 15.0#
6374             ExpectBound 2, 1, 10.0#
        Case 18
6376             ExpectVolume 2672.0#
6377             ExpectBound 0, -1, -10.0#
6378             ExpectBound 1, -1, -15.0#
6379             ExpectBound 2, -1, 0.0#
6380             ExpectBound 0, 1, 10.0#
6381             ExpectBound 1, 1, 15.0#
6382             ExpectBound 2, 1, 10.0#
        Case 19
6384             ExpectVolume 11623.01#
6385             ExpectBound 0, -1, 0.0#
6386             ExpectBound 1, -1, 0.0#
6387             ExpectBound 2, -1, 0.0#
6388             ExpectBound 0, 1, 60.0#
6389             ExpectBound 1, 1, 40.0#
6390             ExpectBound 2, 1, 5.0#
        Case 20
6392             ExpectVolume 11497.35#
6393             ExpectBound 0, -1, 0.0#
6394             ExpectBound 1, -1, 0.0#
6395             ExpectBound 2, -1, 0.0#
6396             ExpectBound 0, 1, 60.0#
6397             ExpectBound 1, 1, 40.0#
6398             ExpectBound 2, 1, 5.0#
        Case 21
6400             ExpectVolume 13288.94#
6401             ExpectBound 0, -1, -30.0#
6402             ExpectBound 1, -1, -30.0#
6403             ExpectBound 2, -1, 0.0#
6404             ExpectBound 0, 1, 30.0#
6405             ExpectBound 1, 1, 30.0#
6406             ExpectBound 2, 1, 5.0#
        Case 22
6408             ExpectVolume 13006.19#
6409             ExpectBound 0, -1, -30.0#
6410             ExpectBound 1, -1, -30.0#
6411             ExpectBound 2, -1, 0.0#
6412             ExpectBound 0, 1, 30.0#
6413             ExpectBound 1, 1, 30.0#
6414             ExpectBound 2, 1, 5.0#
        Case 23
6416             ExpectVolume 6250.0#
6417             ExpectBound 0, -1, -10.0#
6418             ExpectBound 1, -1, -20.0#
6419             ExpectBound 2, -1, 0.0#
6420             ExpectBound 0, 1, 10.0#
6421             ExpectBound 1, 1, 20.0#
6422             ExpectBound 2, 1, 10.0#
        Case 24
6424             ExpectVolume 6300.0#
6425             ExpectBound 0, -1, -10.0#
6426             ExpectBound 1, -1, -20.0#
6427             ExpectBound 2, -1, 0.0#
6428             ExpectBound 0, 1, 10.0#
6429             ExpectBound 1, 1, 20.0#
6430             ExpectBound 2, 1, 10.0#
        Case 25
6432             ExpectVolume 825.71#
        Case 26
6434             ExpectVolume 1290.17#
        Case 27
6436             ExpectBound 0, -1, -10.0#
6437             ExpectBound 1, -1, -10.0#
6438             ExpectBound 2, -1, 0.0#
6439             ExpectBound 0, 1, 10.0#
6440             ExpectBound 1, 1, 10.0#
6441             ExpectBound 2, 1, 30.0#
        Case 28
6443             ExpectBound 0, -1, -10.0#
6444             ExpectBound 1, -1, -10.0#
6445             ExpectBound 2, -1, 0.0#
6446             ExpectBound 0, 1, 10.0#
6447             ExpectBound 1, 1, 10.0#
6448             ExpectBound 2, 1, 40.0#
        Case 29
6450             ExpectVolume 6000.0#
6451             ExpectSize 0, 20.0#
6452             ExpectSize 1, 30.0#
6453             ExpectSize 2, 10.0#
        Case 30
6455             ExpectVolume 9375.0#
6456             ExpectSize 0, 25.0#
6457             ExpectSize 1, 30.0#
6458             ExpectSize 2, 12.5#
        Case 31
6460             ExpectVolume 392.7#
6461             ExpectBound 0, -1, -5.0#
6462             ExpectBound 1, -1, -5.0#
6463             ExpectBound 2, -1, 15.0#
6464             ExpectBound 0, 1, 5.0#
6465             ExpectBound 1, 1, 5.0#
6466             ExpectBound 2, 1, 20.0#
        Case 32
6468             ExpectVolume 392.7#
6469             ExpectBound 0, -1, -5.0#
6470             ExpectBound 1, -1, -5.0#
6471             ExpectBound 2, -1, 20.0#
6472             ExpectBound 0, 1, 5.0#
6473             ExpectBound 1, 1, 5.0#
6474             ExpectBound 2, 1, 25.0#
        Case 33
6476             ExpectVolume 299.43#
        Case 34
6478             ExpectVolume 318.09#
        Case 35
6480             ExpectVolume 6000.0#
6481             ExpectBound 0, -1, -10.0#
6482             ExpectBound 1, -1, -15.0#
6483             ExpectBound 2, -1, 0.0#
6484             ExpectBound 0, 1, 10.0#
6485             ExpectBound 1, 1, 15.0#
6486             ExpectBound 2, 1, 10.0#
        Case 36
6488             ExpectVolume 6000.0#
6489             ExpectBound 0, -1, -10.0#
6490             ExpectBound 1, -1, -15.0#
6491             ExpectBound 2, -1, 0.0#
6492             ExpectBound 0, 1, 10.0#
6493             ExpectBound 1, 1, 15.0#
6494             ExpectBound 2, 1, 10.0#
        Case 37
6496             ExpectVolume 392.7#
6497             ExpectSize 0, 5.0#
6498             ExpectSize 1, 5.0#
6499             ExpectSize 2, 20.0#
        Case 38
6501             ExpectVolume 12000.0#
6502             ExpectBound 0, -1, 0.0#
6503             ExpectBound 1, -1, 0.0#
6504             ExpectBound 2, -1, 0.0#
6505             ExpectBound 0, 1, 100.0#
6506             ExpectBound 1, 1, 60.0#
6507             ExpectBound 2, 1, 2.0#
6508             ExpectSheet "bend_radius", 1.0#
6509             ExpectSheet "k_factor", 0.44#
6510             ExpectSheet "thickness", 2.0#
        Case 39
6512             ExpectVolume 15000.0#
6513             ExpectBound 0, -1, 0.0#
6514             ExpectBound 1, -1, 0.0#
6515             ExpectBound 2, -1, 0.0#
6516             ExpectBound 0, 1, 100.0#
6517             ExpectBound 1, 1, 60.0#
6518             ExpectBound 2, 1, 2.5#
6519             ExpectSheet "bend_radius", 1.0#
6520             ExpectSheet "k_factor", 0.44#
6521             ExpectSheet "thickness", 2.5#
        Case 40
6523             ExpectVolume 15428.32#
6524             ExpectBound 0, -1, 0.0#
6525             ExpectBound 1, -1, 0.0#
6526             ExpectBound 2, -1, 0.0#
6527             ExpectBound 0, 1, 100.0#
6528             ExpectBound 2, 1, 20.0#
6529             ExpectSheet "bend_radius", 1.0#
6530             ExpectSheet "k_factor", 0.44#
6531             ExpectSheet "thickness", 2.0#
        Case 41
6533             ExpectVolume 16428.32#
6534             ExpectBound 0, -1, 0.0#
6535             ExpectBound 1, -1, 0.0#
6536             ExpectBound 2, -1, 0.0#
6537             ExpectBound 0, 1, 100.0#
6538             ExpectBound 2, 1, 25.0#
6539             ExpectSheet "bend_radius", 1.0#
6540             ExpectSheet "k_factor", 0.44#
6541             ExpectSheet "thickness", 2.0#
        Case 42
6543             ExpectSheet "bend_radius", 1.0#
6544             ExpectSheet "k_factor", 0.44#
6545             ExpectSheet "thickness", 2.0#
        Case 43
6547             ExpectSheet "bend_radius", 1.0#
6548             ExpectSheet "k_factor", 0.44#
6549             ExpectSheet "thickness", 2.0#
        Case 44
6551             ExpectSheet "bend_radius", 1.0#
6552             ExpectSheet "k_factor", 0.44#
6553             ExpectSheet "thickness", 2.0#
        Case 45
6555             ExpectBound 0, -1, 0.0#
6556             ExpectBound 1, -1, 0.0#
6557             ExpectBound 2, -1, 0.0#
6558             ExpectBound 0, 1, 100.0#
6559             ExpectBound 2, 1, 20.0#
6560             ExpectSheet "bend_radius", 1.0#
6561             ExpectSheet "k_factor", 0.44#
6562             ExpectSheet "thickness", 2.0#
        Case 46
6564             ExpectBound 0, -1, 0.0#
6565             ExpectBound 1, -1, 0.0#
6566             ExpectBound 2, -1, 0.0#
6567             ExpectBound 0, 1, 100.0#
6568             ExpectBound 2, 1, 20.0#
6569             ExpectSheet "bend_radius", 1.0#
6570             ExpectSheet "k_factor", 0.44#
6571             ExpectSheet "thickness", 2.0#
        Case 47
6573             ExpectVolume 15428.32#
6574             ExpectBound 0, -1, 0.0#
6575             ExpectBound 1, -1, 0.0#
6576             ExpectBound 2, -1, 0.0#
6577             ExpectBound 0, 1, 100.0#
6578             ExpectBound 2, 1, 20.0#
6579             ExpectSheet "bend_radius", 1.0#
6580             ExpectSheet "k_factor", 0.44#
6581             ExpectSheet "thickness", 2.0#
        Case 49
6583             ExpectVolume 15342.48#
6584             ExpectBound 0, -1, 0.0#
6585             ExpectBound 1, -1, 0.0#
6586             ExpectBound 2, -1, 0.0#
6587             ExpectBound 0, 1, 100.0#
6588             ExpectBound 2, 1, 20.0#
6589             ExpectSheet "bend_radius", 2.0#
6590             ExpectSheet "k_factor", 0.3#
6591             ExpectSheet "thickness", 2.0#
        Case 50
6593             ExpectBound 0, -1, 0.0#
6594             ExpectBound 1, -1, 0.0#
6595             ExpectBound 2, -1, 0.0#
6596             ExpectBound 2, 1, 20.0#
6597             ExpectSheet "bend_radius", 1.0#
6598             ExpectSheet "k_factor", 0.44#
6599             ExpectSheet "thickness", 2.0#
        Case 51
6601             ExpectBound 0, -1, 0.0#
6602             ExpectBound 1, -1, 0.0#
6603             ExpectBound 2, -1, 0.0#
6604             ExpectBound 2, 1, 20.0#
6605             ExpectSheet "bend_radius", 1.0#
6606             ExpectSheet "k_factor", 0.44#
6607             ExpectSheet "thickness", 2.0#
        Case 52
6609             ExpectBound 0, -1, 0.0#
6610             ExpectBound 1, -1, 0.0#
6611             ExpectBound 2, -1, 0.0#
6612             ExpectBound 2, 1, 20.0#
6613             ExpectSheet "bend_radius", 1.0#
6614             ExpectSheet "k_factor", 0.44#
6615             ExpectSheet "thickness", 2.0#
        Case 53
6617             ExpectBound 0, -1, 0.0#
6618             ExpectBound 1, -1, 0.0#
6619             ExpectBound 2, -1, 0.0#
6620             ExpectBound 2, 1, 20.0#
6621             ExpectSheet "bend_radius", 1.0#
6622             ExpectSheet "k_factor", 0.44#
6623             ExpectSheet "thickness", 2.0#
        Case 54
6625             ExpectBound 0, -1, 0.0#
6626             ExpectBound 1, -1, 0.0#
6627             ExpectBound 2, -1, 0.0#
6628             ExpectBound 2, 1, 20.0#
6629             ExpectSheet "bend_radius", 1.0#
6630             ExpectSheet "k_factor", 0.44#
6631             ExpectSheet "thickness", 2.0#
        Case 55
6633             ExpectBound 0, -1, 0.0#
6634             ExpectBound 1, -1, 0.0#
6635             ExpectBound 2, -1, 0.0#
6636             ExpectBound 2, 1, 20.0#
6637             ExpectSheet "bend_radius", 1.0#
6638             ExpectSheet "k_factor", 0.44#
6639             ExpectSheet "thickness", 2.0#
        Case 56
6641             ExpectVolume 16970.8#
6642             ExpectSheet "bend_radius", 1.0#
6643             ExpectSheet "k_factor", 0.44#
6644             ExpectSheet "thickness", 2.0#
        Case 57
6646             ExpectVolume 17027.88#
6647             ExpectSheet "bend_radius", 1.0#
6648             ExpectSheet "k_factor", 0.44#
6649             ExpectSheet "thickness", 2.0#
        Case 61
6651             ExpectVolume 16970.8#
6652             ExpectSheet "bend_radius", 1.0#
6653             ExpectSheet "k_factor", 0.44#
6654             ExpectSheet "thickness", 2.0#
        Case 62
6656             ExpectSheet "bend_radius", 1.0#
6657             ExpectSheet "k_factor", 0.44#
6658             ExpectSheet "thickness", 2.0#
        Case 63
6660             ExpectBound 0, -1, 0.0#
6661             ExpectBound 1, -1, 0.0#
6662             ExpectBound 2, -1, 0.0#
6663             ExpectBound 2, 1, 20.0#
6664             ExpectSheet "bend_radius", 1.0#
6665             ExpectSheet "k_factor", 0.44#
6666             ExpectSheet "thickness", 2.0#
        Case 64
6668             ExpectVolume 15428.32#
6669             ExpectSheet "bend_radius", 1.0#
6670             ExpectSheet "k_factor", 0.44#
6671             ExpectSheet "thickness", 2.0#
        Case 65
6673             ExpectVolume 15428.32#
6674             ExpectSheet "bend_radius", 1.0#
6675             ExpectSheet "k_factor", 0.44#
6676             ExpectSheet "thickness", 2.0#
        Case 66
6678             ExpectVolume 15428.32#
6679             ExpectSheet "bend_radius", 1.0#
6680             ExpectSheet "k_factor", 0.44#
6681             ExpectSheet "thickness", 2.0#
        Case 67
6683             ExpectVolume 15428.32#
6684             ExpectSheet "bend_radius", 1.0#
6685             ExpectSheet "k_factor", 0.44#
6686             ExpectSheet "thickness", 2.0#
        Case 68
6688             ExpectVolume 11996.14#
6689             ExpectBound 0, -1, 0.0#
6690             ExpectBound 1, -1, 0.0#
6691             ExpectBound 2, -1, 0.0#
6692             ExpectBound 0, 1, 100.0#
6693             ExpectBound 1, 1, 60.0#
6694             ExpectBound 2, 1, 2.0#
6695             ExpectSheet "bend_radius", 1.0#
6696             ExpectSheet "k_factor", 0.44#
6697             ExpectSheet "thickness", 2.0#
        Case 69
6699             ExpectVolume 11989.27#
6700             ExpectBound 0, -1, 0.0#
6701             ExpectBound 1, -1, 0.0#
6702             ExpectBound 2, -1, 0.0#
6703             ExpectBound 0, 1, 100.0#
6704             ExpectBound 1, 1, 60.0#
6705             ExpectBound 2, 1, 2.0#
6706             ExpectSheet "bend_radius", 1.0#
6707             ExpectSheet "k_factor", 0.44#
6708             ExpectSheet "thickness", 2.0#
        Case 70
6710             ExpectVolume 11984.55#
6711             ExpectBound 0, -1, 0.0#
6712             ExpectBound 1, -1, 0.0#
6713             ExpectBound 2, -1, 0.0#
6714             ExpectBound 0, 1, 100.0#
6715             ExpectBound 1, 1, 60.0#
6716             ExpectBound 2, 1, 2.0#
6717             ExpectSheet "bend_radius", 1.0#
6718             ExpectSheet "k_factor", 0.44#
6719             ExpectSheet "thickness", 2.0#
        Case 71
6721             ExpectVolume 11943.45#
6722             ExpectBound 0, -1, 0.0#
6723             ExpectBound 1, -1, 0.0#
6724             ExpectBound 2, -1, 0.0#
6725             ExpectBound 0, 1, 100.0#
6726             ExpectBound 1, 1, 60.0#
6727             ExpectBound 2, 1, 2.0#
6728             ExpectSheet "bend_radius", 1.0#
6729             ExpectSheet "k_factor", 0.44#
6730             ExpectSheet "thickness", 2.0#
        Case 72
6732             ExpectVolume 11830.35#
6733             ExpectBound 0, -1, 0.0#
6734             ExpectBound 1, -1, 0.0#
6735             ExpectBound 2, -1, 0.0#
6736             ExpectBound 0, 1, 100.0#
6737             ExpectBound 1, 1, 60.0#
6738             ExpectBound 2, 1, 2.0#
6739             ExpectSheet "bend_radius", 1.0#
6740             ExpectSheet "k_factor", 0.44#
6741             ExpectSheet "thickness", 2.0#
        Case 73
6743             ExpectVolume 11660.71#
6744             ExpectBound 0, -1, 0.0#
6745             ExpectBound 1, -1, 0.0#
6746             ExpectBound 2, -1, 0.0#
6747             ExpectBound 0, 1, 100.0#
6748             ExpectBound 1, 1, 60.0#
6749             ExpectBound 2, 1, 2.0#
6750             ExpectSheet "bend_radius", 1.0#
6751             ExpectSheet "k_factor", 0.44#
6752             ExpectSheet "thickness", 2.0#
        Case 74
6754             ExpectVolume 11660.71#
6755             ExpectBound 0, -1, 0.0#
6756             ExpectBound 1, -1, 0.0#
6757             ExpectBound 2, -1, 0.0#
6758             ExpectBound 0, 1, 100.0#
6759             ExpectBound 1, 1, 60.0#
6760             ExpectBound 2, 1, 2.0#
6761             ExpectSheet "bend_radius", 1.0#
6762             ExpectSheet "k_factor", 0.44#
6763             ExpectSheet "thickness", 2.0#
        Case 142
6765             ExpectVolume 791.888#
6766             ExpectBound 0, -1, -11.0#
6767             ExpectBound 1, -1, -0.997#
6768             ExpectBound 2, -1, -11.0#
6769             ExpectBound 0, 1, 11.0#
6770             ExpectBound 1, 1, 20.997#
6771             ExpectBound 2, 1, 11.0#
        Case 143
6773             ExpectVolume 791.888#
6774             ExpectBound 0, -1, -11.0#
6775             ExpectBound 1, -1, -20.997#
6776             ExpectBound 2, -1, -11.0#
6777             ExpectBound 0, 1, 11.0#
6778             ExpectBound 1, 1, 0.997#
6779             ExpectBound 2, 1, 11.0#
        Case 144
6781             ExpectVolume 791.888#
6782             ExpectBound 0, -1, -11.0#
6783             ExpectBound 1, -1, -0.997#
6784             ExpectBound 2, -1, -11.0#
6785             ExpectBound 0, 1, 11.0#
6786             ExpectBound 1, 1, 20.997#
6787             ExpectBound 2, 1, 11.0#
        Case 145
6789             ExpectVolume 791.888#
6790             ExpectBound 0, -1, -11.0#
6791             ExpectBound 1, -1, -0.997#
6792             ExpectBound 2, -1, -11.0#
6793             ExpectBound 0, 1, 11.0#
6794             ExpectBound 1, 1, 20.997#
6795             ExpectBound 2, 1, 11.0#
        Case 146
6797             ExpectVolume 791.888#
6798             ExpectBound 0, -1, -11.0#
6799             ExpectBound 1, -1, -0.997#
6800             ExpectBound 2, -1, -11.0#
6801             ExpectBound 0, 1, 11.0#
6802             ExpectBound 1, 1, 20.997#
6803             ExpectBound 2, 1, 11.0#
        Case 147
6805             ExpectVolume 1580.51#
6806             ExpectBound 1, -1, -1.0#
6807             ExpectBound 1, 1, 1.0#
6808             ExpectSize 0, 57.023#
6809             ExpectSize 1, 2.0#
6810             ExpectSize 2, 59.512#
        Case 148
6812             ExpectBound 1, -1, -0.997#
6813             ExpectBound 1, 1, 20.998#
6814             ExpectSize 0, 28.173#
6815             ExpectSize 1, 21.995#
6816             ExpectSize 2, 28.612#
        Case 149
6818             ExpectBound 0, -1, -11.0#
6819             ExpectBound 1, -1, -0.997#
6820             ExpectBound 2, -1, -11.0#
6821             ExpectBound 0, 1, 11.0#
6822             ExpectBound 2, 1, 11.0#
        Case 150
6824             ExpectVolume 9608.63#
6825             ExpectBound 0, -1, 0.0#
6826             ExpectBound 1, -1, 0.0#
6827             ExpectBound 2, -1, 0.0#
6828             ExpectBound 0, 1, 40.0#
6829             ExpectBound 1, 1, 30.0#
6830             ExpectBound 2, 1, 30.0#
    End Select
6832     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
6836     Select Case index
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
6863     Select Case index
        Case 9
6865             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6866             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6867             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6868             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
6870             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
6871             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
6872             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
6873             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 50
6875             If number = 1 Then CandidateName = "length-less-thickness"
6876             If number = 2 Then CandidateName = "profile-less-thickness"
6877             If number = 3 Then CandidateName = "offset-less-thickness"
6878             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
6880             If number = 1 Then CandidateName = "length-less-thickness"
6881             If number = 2 Then CandidateName = "profile-less-thickness"
6882             If number = 3 Then CandidateName = "offset-less-thickness"
6883             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
6885             If number = 1 Then CandidateName = "length-less-thickness"
6886             If number = 2 Then CandidateName = "profile-less-thickness"
6887             If number = 3 Then CandidateName = "offset-less-thickness"
6888             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
6890             If number = 1 Then CandidateName = "length-less-thickness"
6891             If number = 2 Then CandidateName = "profile-less-thickness"
6892             If number = 3 Then CandidateName = "offset-less-thickness"
6893             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
6895             If number = 1 Then CandidateName = "length-less-thickness"
6896             If number = 2 Then CandidateName = "profile-less-thickness"
6897             If number = 3 Then CandidateName = "offset-less-thickness"
6898             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
6900             If number = 1 Then CandidateName = "length-less-thickness"
6901             If number = 2 Then CandidateName = "profile-less-thickness"
6902             If number = 3 Then CandidateName = "offset-less-thickness"
6903             If number = 4 Then CandidateName = "unchanged-length"
        Case 56
6905             If number = 1 Then CandidateName = "reverse-false"
6906             If number = 2 Then CandidateName = "reverse-true"
6907             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6908             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 57
6910             If number = 1 Then CandidateName = "reverse-false"
6911             If number = 2 Then CandidateName = "reverse-true"
6912             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6913             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
6915             If number = 1 Then CandidateName = "reverse-false"
6916             If number = 2 Then CandidateName = "reverse-true"
6917             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6918             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
6920             If number = 1 Then CandidateName = "reverse-false"
6921             If number = 2 Then CandidateName = "reverse-true"
6922             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
6923             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 63
6925             If number = 1 Then CandidateName = "length-less-thickness"
6926             If number = 2 Then CandidateName = "profile-less-thickness"
6927             If number = 3 Then CandidateName = "offset-less-thickness"
6928             If number = 4 Then CandidateName = "unchanged-length"
        Case 87
6930             If number = 1 Then CandidateName = "edge-distance-align1"
6931             If number = 2 Then CandidateName = "edge-distance-align2"
6932             If number = 3 Then CandidateName = "face-distance-align1"
6933             If number = 4 Then CandidateName = "face-distance-align2"
6934             If number = 5 Then CandidateName = "face-distance-flip"
        Case 142
6936             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6937             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6938             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6939             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6940             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6941             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6942             If number = 7 Then CandidateName = "edge-start-vertex"
6943             If number = 8 Then CandidateName = "curve-start-vertex"
6944             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 143
6946             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6947             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6948             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6949             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6950             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6951             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6952             If number = 7 Then CandidateName = "edge-start-vertex"
6953             If number = 8 Then CandidateName = "curve-start-vertex"
6954             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 144
6956             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6957             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6958             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6959             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6960             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6961             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6962             If number = 7 Then CandidateName = "edge-start-vertex"
6963             If number = 8 Then CandidateName = "curve-start-vertex"
6964             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 145
6966             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6967             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6968             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6969             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6970             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6971             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6972             If number = 7 Then CandidateName = "edge-start-vertex"
6973             If number = 8 Then CandidateName = "curve-start-vertex"
6974             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 146
6976             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6977             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6978             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6979             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6980             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6981             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6982             If number = 7 Then CandidateName = "edge-start-vertex"
6983             If number = 8 Then CandidateName = "curve-start-vertex"
6984             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 147
6986             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6987             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6988             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6989             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
6990             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
6991             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
6992             If number = 7 Then CandidateName = "edge-start-vertex"
6993             If number = 8 Then CandidateName = "curve-start-vertex"
6994             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 148
6996             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
6997             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
6998             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
6999             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
7000             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
7001             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
7002             If number = 7 Then CandidateName = "edge-start-vertex"
7003             If number = 8 Then CandidateName = "curve-start-vertex"
7004             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 149
7006             If number = 1 Then CandidateName = "segments-only-height-pitch"
7007             If number = 2 Then CandidateName = "first-pitch-before-insert"
7008             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Sub PlacementChecks(ByVal index As Long)
7013     placementProblems = "": placementChecked = 0: placementSkipped = 0
7014     Select Case index
        Case 98
7016             RefreshComponents
7017             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7018             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 99
7020             RefreshComponents
7021             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7022             CheckPlacement "block2", Array(40.0#, 0.0#, 20.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#), True, True
        Case 100
7024             RefreshComponents
7025             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7026             CheckPlacement "block2", Array(40.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#), True, True
        Case 101
7028             RefreshComponents
7029             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7030             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7031             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 102
7033             RefreshComponents
7034             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7035             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7036             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 103
7038             RefreshComponents
7039             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7040             CheckPlacement "sub/block", Array(60.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7041             CheckPlacement "sub/pin", Array(60.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 104
7043             RefreshComponents
7044             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7045             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7046             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 105
7048             RefreshComponents
7049             CheckPlacement "mid/ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7050             CheckPlacement "mid/pair/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7051             CheckPlacement "mid/pair/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7052             CheckPlacement "mid2/ring", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7053             CheckPlacement "mid2/pair/block", Array(80.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7054             CheckPlacement "mid2/pair/pin", Array(80.0#, 0.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 106
7056             RefreshComponents
7057             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7058             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 107
7060             RefreshComponents
7061             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7062             CheckPlacement "block2", Array(5.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 108
7064             RefreshComponents
7065             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7066             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 109
7068             RefreshComponents
7069             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7070             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 110
7072             RefreshComponents
7073             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7074             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 111
7076             RefreshComponents
7077             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7078             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 112
7080             RefreshComponents
7081             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7082             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 113
7084             RefreshComponents
7085             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7086             CheckPlacement "block2", Array(20.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 114
7088             RefreshComponents
7089             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7090             CheckPlacement "block2", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 115
7092             RefreshComponents
7093             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7094             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 116
7096             RefreshComponents
7097             CheckPlacement "ring", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7098             CheckPlacement "block", Array(0.0#, 0.0#, 35.0#), Array(0.707107#, -0.707107#, 0.0#, 0.707107#, 0.707107#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 117
7100             RefreshComponents
7101             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7102             CheckPlacement "block2", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 118
7104             RefreshComponents
7105             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7106             CheckPlacement "block2", Array(15.0#, 5.0#, 10.0#), Array(0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 119
7108             RefreshComponents
7109             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7110             CheckPlacement "block2", Array(20.0#, -20.0#, 10.0#), Array(0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
        Case 120
7112             RefreshComponents
7113             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7114             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 121
7116             RefreshComponents
7117             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7118             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025#, -0.5#, 0.0#, 0.5#, 0.866025#), True, False
        Case 122
7120             RefreshComponents
7121             CheckPlacement "block", Array(0.0#, 0.0#, -10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7122             CheckPlacement "pin", Array(0.0#, 0.0#, 0.0#), Array(0.707107#, 0.0#, 0.707107#, 0.0#, 1.0#, 0.0#, -0.707107#, 0.0#, 0.707107#), True, False
        Case 123
7124             RefreshComponents
7125             CheckPlacement "fillet", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), False, False
7126             CheckPlacement "fillet_m", Array(40.0#, 0.0#, 0.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), False, False
7127             CheckBox Array(-10.0#, -15.0#, 0.0#, 50.0#, 15.0#, 10.0#)
        Case 124
7129             RefreshComponents
7130             CheckPlacement "fillet", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), False, False
7131             CheckPlacement "fillet_m", Array(0.0#, 80.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), False, False
7132             CheckBox Array(-10.0#, -15.0#, 0.0#, 10.0#, 95.0#, 10.0#)
        Case 125
7134             RefreshComponents
7135             CheckPlacement "fillet", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7136             CheckPlacement "fillet_m", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7137             CheckState "fillet_m", Empty, Empty, Empty, "P04a-mirrored"
7138             CheckBox Array(-10.0#, -15.0#, 0.0#, 50.0#, 15.0#, 10.0#)
        Case 126
7140             RefreshComponents
7141             CheckPlacement "pair#1/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7142             CheckPlacement "pair#1/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7143             CheckPlacement "pair#2/block", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7144             CheckPlacement "pair#2/pin", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7145             CheckPlacement "pair#3/block", Array(80.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7146             CheckPlacement "pair#3/pin", Array(80.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 127
7148             RefreshComponents
7149             CheckPlacement "pair#1/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7150             CheckPlacement "pair#1/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7151             CheckPlacement "pair#2/block", Array(25.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7152             CheckPlacement "pair#2/pin", Array(25.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 128
7154             RefreshComponents
7155             CheckPlacement "pair#1/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7156             CheckPlacement "pair#1/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7157             CheckPlacement "pair#2/block", Array(0.0#, 40.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7158             CheckPlacement "pair#2/pin", Array(0.0#, 40.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7159             CheckPlacement "pair#3/block", Array(0.0#, 80.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7160             CheckPlacement "pair#3/pin", Array(0.0#, 80.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 129
7162             RefreshComponents
7163             CheckPlacement "pair#1/block", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7164             CheckPlacement "pair#1/pin", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7165             CheckPlacement "pair#2/block", Array(-20.0#, 34.641016#, 0.0#), Array(-0.5#, -0.866025#, 0.0#, 0.866025#, -0.5#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7166             CheckPlacement "pair#2/pin", Array(-20.0#, 34.641016#, 10.0#), Array(-0.5#, -0.866025#, 0.0#, 0.866025#, -0.5#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7167             CheckPlacement "pair#3/block", Array(-20.0#, -34.641016#, 0.0#), Array(-0.5#, 0.866025#, 0.0#, -0.866025#, -0.5#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7168             CheckPlacement "pair#3/pin", Array(-20.0#, -34.641016#, 10.0#), Array(-0.5#, 0.866025#, 0.0#, -0.866025#, -0.5#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 130
7170             RefreshComponents
7171             CheckPlacement "pair#1/block", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7172             CheckPlacement "pair#1/pin", Array(40.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7173             CheckPlacement "pair#2/block", Array(-40.0#, 0.0#, 0.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7174             CheckPlacement "pair#2/pin", Array(-40.0#, 0.0#, 10.0#), Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 131
7176             RefreshComponents
7177             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7178             CheckState "block", Empty, True, Empty, Empty
7179             CheckPlacement "pin", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7180             CheckState "pin", Empty, True, Empty, Empty
        Case 132
7182             RefreshComponents
7183             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7184             CheckState "block", Empty, True, Empty, Empty
7185             CheckPlacement "pin", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7186             CheckState "pin", Empty, False, Empty, Empty
        Case 133
7188             RefreshComponents
7189             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7190             CheckState "block", Empty, True, Empty, Empty
7191             CheckPlacement "pin", Array(40.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7192             CheckState "pin", Empty, True, Empty, Empty
        Case 134
7194             RefreshComponents
7195             CheckPlacement "pair1/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7196             CheckState "pair1/block", Empty, Empty, False, Empty
7197             CheckPlacement "pair1/pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7198             CheckState "pair1/pin", Empty, Empty, False, Empty
7199             CheckPlacement "pair2/block", Array(50.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7200             CheckState "pair2/block", Empty, Empty, True, Empty
7201             CheckPlacement "pair2/pin", Array(56.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7202             CheckState "pair2/pin", Empty, Empty, True, Empty
        Case 135
7204             RefreshComponents
7205             CheckPlacement "pair1/block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7206             CheckState "pair1/block", Empty, Empty, True, Empty
7207             CheckPlacement "pair1/pin", Array(-6.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7208             CheckState "pair1/pin", Empty, Empty, True, Empty
7209             CheckPlacement "pair2/block", Array(50.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7210             CheckState "pair2/block", Empty, Empty, True, Empty
7211             CheckPlacement "pair2/pin", Array(56.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7212             CheckState "pair2/pin", Empty, Empty, True, Empty
        Case 136
7214             RefreshComponents
7215             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7216             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7217             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 137
7219             RefreshComponents
7220             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7221             placementSkipped = placementSkipped + 1
7222             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 138
7224             RefreshComponents
7225             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7226             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7227             placementSkipped = placementSkipped + 1
        Case 139
7229             RefreshComponents
7230             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7231             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
7232             CheckPlacement "ring", Array(60.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 140
7234             RefreshComponents
7235             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7236             CheckState "block", "Tall", Empty, Empty, Empty
7237             CheckPlacement "pin", Array(0.0#, 0.0#, 12.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
        Case 141
7239             RefreshComponents
7240             CheckPlacement "block", Array(0.0#, 0.0#, 0.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, True
7241             CheckState "block", "Default", Empty, Empty, Empty
7242             CheckPlacement "pin", Array(0.0#, 0.0#, 10.0#), Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#), True, False
    End Select
7244     FinishPlacements
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
7248     Select Case index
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
7405     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
7409     Select Case index
        Case 151: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
7415     Select Case index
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
7492             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7493             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
7495             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7496             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
7498             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7499             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
7501             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7502             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
7504             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7505             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
7507             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7508             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
7510             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7511             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
7513             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7514             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
7516             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7517             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
7519             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7520             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
7522             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7523             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 86
7525             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
7526             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
7528             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
7529             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
7531             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7532             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
7534             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7535             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 90
7537             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7538             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
7540             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7541             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
7543             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7544             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
7546             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7547             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
7549             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7550             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
7552             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7553             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
7555             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7556             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
7558             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7559             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 98
7561             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7562             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 99
7564             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7565             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 100
7567             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7568             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 101
7570             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7571             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7572             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 102
7574             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7575             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7576             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 103
7578             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7579             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7580             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 104
7582             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7583             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7584             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 105
7586             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7587             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7588             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 106
7590             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7591             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 107
7593             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7594             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 108
7596             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7597             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 109
7599             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
7600             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 110
7602             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
7603             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 111
7605             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
7606             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 112
7608             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7609             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 113
7611             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7612             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 114
7614             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7615             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 115
7617             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
7618             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 116
7620             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
7621             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 117
7623             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7624             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 118
7626             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7627             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 119
7629             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7630             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
        Case 120
7632             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7633             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 121
7635             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7636             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 122
7638             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7639             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 123
7641             If Len(Dir$(folder & "\" & "P04a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P04a was not built successfully"
        Case 124
7643             If Len(Dir$(folder & "\" & "P04a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P04a was not built successfully"
        Case 125
7645             If Len(Dir$(folder & "\" & "P04a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P04a was not built successfully"
        Case 126
7647             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7648             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 127
7650             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7651             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 128
7653             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7654             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 129
7656             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7657             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 130
7659             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7660             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 131
7662             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7663             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 132
7665             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7666             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 133
7668             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7669             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7670             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 134
7672             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7673             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 135
7675             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7676             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 136
7678             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7679             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7680             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 137
7682             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7683             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7684             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 138
7686             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7687             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7688             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 139
7690             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7691             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
7692             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 140
7694             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7695             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7696             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 141
7698             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7699             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
7700             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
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
7711             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
7716     Select Case index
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
        Case 123: DependencyIds = "P04a"
        Case 124: DependencyIds = "P04a"
        Case 125: DependencyIds = "P04a"
        Case 126: DependencyIds = "P01a,P16a"
        Case 127: DependencyIds = "P01a,P16a"
        Case 128: DependencyIds = "P01a,P16a"
        Case 129: DependencyIds = "P01a,P16a"
        Case 130: DependencyIds = "P01a,P16a"
        Case 131: DependencyIds = "P01a,P16a"
        Case 132: DependencyIds = "P01a,P16a"
        Case 133: DependencyIds = "P01a,P01a,P16a"
        Case 134: DependencyIds = "P01a,P16a"
        Case 135: DependencyIds = "P01a,P16a"
        Case 136: DependencyIds = "P01a,P16a,P02a"
        Case 137: DependencyIds = "P01a,P16a,P02a"
        Case 138: DependencyIds = "P01a,P16a,P02a"
        Case 139: DependencyIds = "P01a,P16a,P02a"
        Case 140: DependencyIds = "P01a,P01a,P16a"
        Case 141: DependencyIds = "P01a,P01a,P16a"
        Case 151: DependencyIds = "D04a"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7793     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7796     doc.ClearSelection2 True
7797     StartSketch "XY", Nothing, 0.0#
7798     p = LocalPoint(0.0#, 0.0#, 0.0#)
7799     q = p
7800     p(0) = p(0) - 0.01#
7801     p(1) = p(1) - 0.015#
7802     q(0) = q(0) + 0.01#
7803     q(1) = q(1) + 0.015#
7804     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7805     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7807     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7808     EndEntity
7809     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7810     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7811     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7815     doc.SketchManager.InsertSketch True
7816     Set feature = NewestFeature()
7817     Remember "0", feature
7818     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7821     doc.ClearSelection2 True
7822     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7824     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7826     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7827     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7835     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7838     doc.ClearSelection2 True
7839     StartSketch "XY", Nothing, 0.0#
7840     p = LocalPoint(0.0#, 0.0#, 0.0#)
7841     q = p
7842     p(0) = p(0) - 0.01#
7843     p(1) = p(1) - 0.015#
7844     q(0) = q(0) + 0.01#
7845     q(1) = q(1) + 0.015#
7846     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7847     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7849     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7850     EndEntity
7851     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7852     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7853     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7855     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7857     doc.SketchManager.InsertSketch True
7858     Set feature = NewestFeature()
7859     Remember "0", feature
7860     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7863     doc.ClearSelection2 True
7864     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7866     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7868     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7869     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7878     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7881     doc.ClearSelection2 True
7882     StartSketch "XZ", Nothing, 0.0#
7883     p = LocalPoint(0.02#, 0.0#, 0.0#)
7884     q = LocalPoint(0.03#, 0.0#, 0.04#)
7885     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7886     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7888     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7889     EndEntity
7890     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7891     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7892     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7894     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7896     doc.SketchManager.InsertSketch True
7897     Set feature = NewestFeature()
7898     Remember "0", feature
7899     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7902     doc.ClearSelection2 True
7903     Set feature = Ref("last")
7904     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7908     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7910     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7912     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7913     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
7922     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7925     doc.ClearSelection2 True
7926     StartSketch "XZ", Nothing, 0.0#
7927     p = LocalPoint(0.02#, 0.0#, 0.0#)
7928     q = LocalPoint(0.03#, 0.0#, 0.04#)
7929     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7930     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7932     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7933     EndEntity
7934     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7935     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7936     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7938     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7940     doc.SketchManager.InsertSketch True
7941     Set feature = NewestFeature()
7942     Remember "0", feature
7943     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
7944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7946     doc.ClearSelection2 True
7947     Set feature = Ref("last")
7948     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7950     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7952     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7954     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
7956     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
7957     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7966     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7969     doc.ClearSelection2 True
7970     StartSketch "XY", Nothing, 0.0#
7971     p = LocalPoint(0.0#, 0.0#, 0.0#)
7972     q = p
7973     p(0) = p(0) - 0.01#
7974     p(1) = p(1) - 0.015#
7975     q(0) = q(0) + 0.01#
7976     q(1) = q(1) + 0.015#
7977     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7978     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7980     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7981     EndEntity
7982     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7983     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7984     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7986     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7988     doc.SketchManager.InsertSketch True
7989     Set feature = NewestFeature()
7990     Remember "0", feature
7991     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7994     doc.ClearSelection2 True
7995     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7997     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7999     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8000     Remember "1", feature
8001     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8004     doc.ClearSelection2 True
8005     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
8006     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8008     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8009     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8018     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8021     doc.ClearSelection2 True
8022     StartSketch "XY", Nothing, 0.0#
8023     p = LocalPoint(0.0#, 0.0#, 0.0#)
8024     q = p
8025     p(0) = p(0) - 0.01#
8026     p(1) = p(1) - 0.015#
8027     q(0) = q(0) + 0.01#
8028     q(1) = q(1) + 0.015#
8029     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8030     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8032     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8033     EndEntity
8034     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8035     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8036     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8038     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8040     doc.SketchManager.InsertSketch True
8041     Set feature = NewestFeature()
8042     Remember "0", feature
8043     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8046     doc.ClearSelection2 True
8047     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8049     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8051     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8052     Remember "1", feature
8053     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
8058     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8060     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
8061     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8069     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8072     doc.ClearSelection2 True
8073     StartSketch "XY", Nothing, 0.0#
8074     p = LocalPoint(0.0#, 0.0#, 0.0#)
8075     q = p
8076     p(0) = p(0) - 0.01#
8077     p(1) = p(1) - 0.015#
8078     q(0) = q(0) + 0.01#
8079     q(1) = q(1) + 0.015#
8080     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8081     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8083     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8084     EndEntity
8085     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8086     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8087     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8089     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8091     doc.SketchManager.InsertSketch True
8092     Set feature = NewestFeature()
8093     Remember "0", feature
8094     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8097     doc.ClearSelection2 True
8098     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8100     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8102     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8103     Remember "1", feature
8104     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
8105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8107     doc.ClearSelection2 True
8108     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
8110     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
8111     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8112     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8120     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8123     doc.ClearSelection2 True
8124     StartSketch "XY", Nothing, 0.0#
8125     p = LocalPoint(0.0#, 0.0#, 0.0#)
8126     q = p
8127     p(0) = p(0) - 0.01#
8128     p(1) = p(1) - 0.015#
8129     q(0) = q(0) + 0.01#
8130     q(1) = q(1) + 0.015#
8131     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8132     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8134     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8135     EndEntity
8136     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8137     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8138     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8140     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8142     doc.SketchManager.InsertSketch True
8143     Set feature = NewestFeature()
8144     Remember "0", feature
8145     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8148     doc.ClearSelection2 True
8149     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8151     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8153     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8154     Remember "1", feature
8155     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
8156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8158     doc.ClearSelection2 True
8159     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
8161     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
8162     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8163     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8171     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8174     doc.ClearSelection2 True
8175     StartSketch "XY", Nothing, 0.0#
8176     p = LocalPoint(0.0#, 0.0#, 0.0#)
8177     q = p
8178     p(0) = p(0) - 0.01#
8179     p(1) = p(1) - 0.015#
8180     q(0) = q(0) + 0.01#
8181     q(1) = q(1) + 0.015#
8182     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8183     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8185     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8186     EndEntity
8187     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8188     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8189     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8191     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8193     doc.SketchManager.InsertSketch True
8194     Set feature = NewestFeature()
8195     Remember "0", feature
8196     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8199     doc.ClearSelection2 True
8200     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8202     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8204     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8205     Remember "1", feature
8206     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
8207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8209     doc.ClearSelection2 True
8210     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
8211     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
8213     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
8214     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8215     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
8225     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8228     doc.ClearSelection2 True
8229     StartSketch "XY", Nothing, 0.0#
8230     p = LocalPoint(0.0#, 0.0#, 0.0#)
8231     q = p
8232     p(0) = p(0) - 0.01#
8233     p(1) = p(1) - 0.015#
8234     q(0) = q(0) + 0.01#
8235     q(1) = q(1) + 0.015#
8236     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8237     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8239     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8240     EndEntity
8241     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8242     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8243     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8245     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8247     doc.SketchManager.InsertSketch True
8248     Set feature = NewestFeature()
8249     Remember "0", feature
8250     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8253     doc.ClearSelection2 True
8254     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8256     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8258     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8259     Remember "1", feature
8260     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
8261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8263     doc.ClearSelection2 True
8264     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
8265     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
8266     If Not IsFilletCandidate(probeCandidate) Then
8267         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
8268         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
8270         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
8271         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
8272         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
8274         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
8276     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
8277     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
8287     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8290     doc.ClearSelection2 True
8291     StartSketch "XY", Nothing, 0.0#
8292     p = LocalPoint(0.0#, 0.0#, 0.0#)
8293     q = p
8294     p(0) = p(0) - 0.01#
8295     p(1) = p(1) - 0.015#
8296     q(0) = q(0) + 0.01#
8297     q(1) = q(1) + 0.015#
8298     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8299     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8301     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8302     EndEntity
8303     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8304     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8305     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8307     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8309     doc.SketchManager.InsertSketch True
8310     Set feature = NewestFeature()
8311     Remember "0", feature
8312     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8315     doc.ClearSelection2 True
8316     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8318     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8320     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8321     Remember "1", feature
8322     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
8323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8325     doc.ClearSelection2 True
8326     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
8327     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
8328     If Not IsFilletCandidate(probeCandidate) Then
8329         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
8330         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
8332         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
8333         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
8334         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
8336         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
8338     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
8339     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8347     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8350     doc.ClearSelection2 True
8351     StartSketch "XY", Nothing, 0.0#
8352     p = LocalPoint(0.0#, 0.0#, 0.0#)
8353     q = p
8354     p(0) = p(0) - 0.01#
8355     p(1) = p(1) - 0.015#
8356     q(0) = q(0) + 0.01#
8357     q(1) = q(1) + 0.015#
8358     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8359     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8361     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8362     EndEntity
8363     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8364     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8365     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8367     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8369     doc.SketchManager.InsertSketch True
8370     Set feature = NewestFeature()
8371     Remember "0", feature
8372     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8375     doc.ClearSelection2 True
8376     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8378     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8380     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8381     Remember "1", feature
8382     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
8383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8385     doc.ClearSelection2 True
8386     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
8388     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
8389     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8390     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8398     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8401     doc.ClearSelection2 True
8402     StartSketch "XY", Nothing, 0.0#
8403     p = LocalPoint(0.0#, 0.0#, 0.0#)
8404     q = p
8405     p(0) = p(0) - 0.01#
8406     p(1) = p(1) - 0.015#
8407     q(0) = q(0) + 0.01#
8408     q(1) = q(1) + 0.015#
8409     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8410     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8412     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8413     EndEntity
8414     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8415     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8416     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8418     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8420     doc.SketchManager.InsertSketch True
8421     Set feature = NewestFeature()
8422     Remember "0", feature
8423     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8426     doc.ClearSelection2 True
8427     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8429     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8431     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8432     Remember "1", feature
8433     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
8434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8436     doc.ClearSelection2 True
8437     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
8439     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
8440     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8441     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8449     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8452     doc.ClearSelection2 True
8453     StartSketch "XY", Nothing, 0.0#
8454     p = LocalPoint(0.0#, 0.0#, 0.0#)
8455     q = p
8456     p(0) = p(0) - 0.01#
8457     p(1) = p(1) - 0.015#
8458     q(0) = q(0) + 0.01#
8459     q(1) = q(1) + 0.015#
8460     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8461     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8463     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8464     EndEntity
8465     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8466     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8467     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8469     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8471     doc.SketchManager.InsertSketch True
8472     Set feature = NewestFeature()
8473     Remember "0", feature
8474     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8477     doc.ClearSelection2 True
8478     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8480     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8482     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8483     Remember "1", feature
8484     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
8485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8487     doc.ClearSelection2 True
8488     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
8489     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
8491     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
8492     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8493     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8501     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8504     doc.ClearSelection2 True
8505     StartSketch "XY", Nothing, 0.0#
8506     p = LocalPoint(0.0#, 0.0#, 0.0#)
8507     q = p
8508     p(0) = p(0) - 0.01#
8509     p(1) = p(1) - 0.015#
8510     q(0) = q(0) + 0.01#
8511     q(1) = q(1) + 0.015#
8512     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8513     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8515     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8516     EndEntity
8517     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8518     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8519     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8523     doc.SketchManager.InsertSketch True
8524     Set feature = NewestFeature()
8525     Remember "0", feature
8526     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8529     doc.ClearSelection2 True
8530     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8532     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8534     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8535     Remember "1", feature
8536     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
8537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8539     doc.ClearSelection2 True
8540     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
8541     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
8543     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
8544     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8545     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8553     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8556     doc.ClearSelection2 True
8557     StartSketch "XY", Nothing, 0.0#
8558     p = LocalPoint(0.0#, 0.0#, 0.0#)
8559     q = p
8560     p(0) = p(0) - 0.01#
8561     p(1) = p(1) - 0.015#
8562     q(0) = q(0) + 0.01#
8563     q(1) = q(1) + 0.015#
8564     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8565     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8567     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8568     EndEntity
8569     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8570     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8571     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8573     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8575     doc.SketchManager.InsertSketch True
8576     Set feature = NewestFeature()
8577     Remember "0", feature
8578     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8581     doc.ClearSelection2 True
8582     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8584     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8586     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8587     Remember "1", feature
8588     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
8589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8591     doc.ClearSelection2 True
8592     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
8593     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8594     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8602     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8605     doc.ClearSelection2 True
8606     StartSketch "XY", Nothing, 0.0#
8607     p = LocalPoint(0.0#, 0.0#, 0.0#)
8608     q = p
8609     p(0) = p(0) - 0.01#
8610     p(1) = p(1) - 0.015#
8611     q(0) = q(0) + 0.01#
8612     q(1) = q(1) + 0.015#
8613     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8614     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8616     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8617     EndEntity
8618     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8619     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8620     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8624     doc.SketchManager.InsertSketch True
8625     Set feature = NewestFeature()
8626     Remember "0", feature
8627     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8630     doc.ClearSelection2 True
8631     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8633     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8635     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8636     Remember "1", feature
8637     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
8638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8640     doc.ClearSelection2 True
8641     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
8642     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
8643     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8651     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8654     doc.ClearSelection2 True
8655     StartSketch "XY", Nothing, 0.0#
8656     p = LocalPoint(0.0#, 0.0#, 0.0#)
8657     q = p
8658     p(0) = p(0) - 0.01#
8659     p(1) = p(1) - 0.015#
8660     q(0) = q(0) + 0.01#
8661     q(1) = q(1) + 0.015#
8662     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8663     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8665     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8666     EndEntity
8667     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8668     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8669     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8671     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8673     doc.SketchManager.InsertSketch True
8674     Set feature = NewestFeature()
8675     Remember "0", feature
8676     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8679     doc.ClearSelection2 True
8680     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8682     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8684     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8685     Remember "1", feature
8686     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
8687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8689     doc.ClearSelection2 True
8690     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
8692     doc.InsertFeatureShell 0.0015#, False
8693     Set feature = NewestFeature()
8694     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
8696     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
8697     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8705     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8708     doc.ClearSelection2 True
8709     StartSketch "XY", Nothing, 0.0#
8710     p = LocalPoint(0.0#, 0.0#, 0.0#)
8711     q = p
8712     p(0) = p(0) - 0.01#
8713     p(1) = p(1) - 0.015#
8714     q(0) = q(0) + 0.01#
8715     q(1) = q(1) + 0.015#
8716     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8717     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8719     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8720     EndEntity
8721     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8722     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8723     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8725     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8727     doc.SketchManager.InsertSketch True
8728     Set feature = NewestFeature()
8729     Remember "0", feature
8730     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8733     doc.ClearSelection2 True
8734     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8736     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8738     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8739     Remember "1", feature
8740     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
8741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8743     doc.ClearSelection2 True
8744     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
8746     doc.InsertFeatureShell 0.002#, False
8747     Set feature = NewestFeature()
8748     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
8750     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
8751     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8762     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8765     doc.ClearSelection2 True
8766     StartSketch "XY", Nothing, 0.0#
8767     p = LocalPoint(0.0#, 0.0#, 0.0#)
8768     q = LocalPoint(0.06#, 0.04#, 0.0#)
8769     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8770     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8772     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8773     EndEntity
8774     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8775     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8776     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8778     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8780     doc.SketchManager.InsertSketch True
8781     Set feature = NewestFeature()
8782     Remember "0", feature
8783     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8786     doc.ClearSelection2 True
8787     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8789     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8791     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8792     Remember "1", feature
8793     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8796     doc.ClearSelection2 True
8797     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
8798     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8800     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8801     Remember "hole", feature
8802     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
8803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8805     doc.ClearSelection2 True
8806     Set axis1 = WorldAxis(1, 0, 0)
8807     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8809     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8811     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8813     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8814     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8816     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8818     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
8819     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8830     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8833     doc.ClearSelection2 True
8834     StartSketch "XY", Nothing, 0.0#
8835     p = LocalPoint(0.0#, 0.0#, 0.0#)
8836     q = LocalPoint(0.06#, 0.04#, 0.0#)
8837     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8838     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8840     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8841     EndEntity
8842     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8843     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8844     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8848     doc.SketchManager.InsertSketch True
8849     Set feature = NewestFeature()
8850     Remember "0", feature
8851     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8854     doc.ClearSelection2 True
8855     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8857     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8859     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8860     Remember "1", feature
8861     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8864     doc.ClearSelection2 True
8865     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
8866     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8868     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8869     Remember "hole", feature
8870     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
8871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8873     doc.ClearSelection2 True
8874     Set axis1 = WorldAxis(1, 0, 0)
8875     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8877     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8879     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8881     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8882     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8884     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8886     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
8887     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8896     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8899     doc.ClearSelection2 True
8900     StartSketch "XY", Nothing, 0.0#
8901     p = LocalPoint(0.0#, 0.0#, 0.0#)
8902     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8903     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8905     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8906     EndEntity
8907     Require segment, "Sketch entity creation failed"
8908     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8910     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8912     doc.SketchManager.InsertSketch True
8913     Set feature = NewestFeature()
8914     Remember "0", feature
8915     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8918     doc.ClearSelection2 True
8919     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8921     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8923     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8924     Remember "1", feature
8925     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8928     doc.ClearSelection2 True
8929     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8930     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8932     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8933     Remember "hole", feature
8934     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8937     doc.ClearSelection2 True
8938     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
8940     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8942     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
8943     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8945     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
8947     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
8948     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
8957     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8960     doc.ClearSelection2 True
8961     StartSketch "XY", Nothing, 0.0#
8962     p = LocalPoint(0.0#, 0.0#, 0.0#)
8963     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
8964     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8966     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
8967     EndEntity
8968     Require segment, "Sketch entity creation failed"
8969     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8971     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8973     doc.SketchManager.InsertSketch True
8974     Set feature = NewestFeature()
8975     Remember "0", feature
8976     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8979     doc.ClearSelection2 True
8980     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8982     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8984     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8985     Remember "1", feature
8986     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8989     doc.ClearSelection2 True
8990     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
8991     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8993     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8994     Remember "hole", feature
8995     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
8996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8998     doc.ClearSelection2 True
8999     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
9001     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9003     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
9004     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9006     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
9008     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
9009     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9017     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9020     doc.ClearSelection2 True
9021     StartSketch "XY", Nothing, 0.0#
9022     p = LocalPoint(0.0#, 0.0#, 0.0#)
9023     q = p
9024     p(0) = p(0) - 0.01#
9025     p(1) = p(1) - 0.015#
9026     q(0) = q(0) + 0.01#
9027     q(1) = q(1) + 0.015#
9028     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9029     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9031     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9032     EndEntity
9033     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9034     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9035     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9037     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9039     doc.SketchManager.InsertSketch True
9040     Set feature = NewestFeature()
9041     Remember "0", feature
9042     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9045     doc.ClearSelection2 True
9046     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9048     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9050     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9051     Remember "1", feature
9052     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
9053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9055     doc.ClearSelection2 True
9056     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
9057     p = LocalPoint(0.0#, 0.015#, 0.005#)
9058     q = p
9059     p(0) = p(0) - 0.0025#
9060     p(1) = p(1) - 0.0025#
9061     q(0) = q(0) + 0.0025#
9062     q(1) = q(1) + 0.0025#
9063     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9064     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9066     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9067     EndEntity
9068     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9069     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9070     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9072     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9074     doc.SketchManager.InsertSketch True
9075     Set feature = NewestFeature()
9076     Remember "boss_profile", feature
9077     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
9078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9080     doc.ClearSelection2 True
9081     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9083     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9085     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
9086     Remember "boss", feature
9087     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
9088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9090     doc.ClearSelection2 True
9091     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
9093     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9095     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9096     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9098     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9100     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9101     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9109     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9112     doc.ClearSelection2 True
9113     StartSketch "XY", Nothing, 0.0#
9114     p = LocalPoint(0.0#, 0.0#, 0.0#)
9115     q = p
9116     p(0) = p(0) - 0.01#
9117     p(1) = p(1) - 0.015#
9118     q(0) = q(0) + 0.01#
9119     q(1) = q(1) + 0.015#
9120     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9121     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9123     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9124     EndEntity
9125     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9126     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9127     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9129     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9131     doc.SketchManager.InsertSketch True
9132     Set feature = NewestFeature()
9133     Remember "0", feature
9134     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9137     doc.ClearSelection2 True
9138     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9140     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9142     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9143     Remember "1", feature
9144     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
9145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9147     doc.ClearSelection2 True
9148     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
9149     p = LocalPoint(0.0#, 0.015#, 0.005#)
9150     q = p
9151     p(0) = p(0) - 0.003#
9152     p(1) = p(1) - 0.0025#
9153     q(0) = q(0) + 0.003#
9154     q(1) = q(1) + 0.0025#
9155     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9156     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9158     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9159     EndEntity
9160     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9161     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9162     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9164     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9166     doc.SketchManager.InsertSketch True
9167     Set feature = NewestFeature()
9168     Remember "boss_profile", feature
9169     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
9170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9172     doc.ClearSelection2 True
9173     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9175     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9177     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
9178     Remember "boss", feature
9179     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
9180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9182     doc.ClearSelection2 True
9183     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
9185     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9187     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9188     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9190     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9192     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9193     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
9202     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
9203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9205     doc.ClearSelection2 True
9206     StartSketch "XY", Nothing, 0.0#
9207     p = LocalPoint(0.0#, 0.0#, 0.0#)
9208     q = LocalPoint(0.03#, 0.0#, 0.0#)
9209     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9210     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9212     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9213     EndEntity
9214     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9216     segment.ConstructionGeometry = False
9217     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9218     p = LocalPoint(0.03#, 0.0#, 0.0#)
9219     q = LocalPoint(0.04#, 0.01#, 0.0#)
9220     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
9221     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
9222     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
9224     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
9225     EndEntity
9226     Require segment, "Sketch entity creation failed"
9227     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
9228     p = LocalPoint(0.04#, 0.01#, 0.0#)
9229     q = LocalPoint(0.04#, 0.03#, 0.0#)
9230     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9231     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9233     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9234     EndEntity
9235     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9237     segment.ConstructionGeometry = False
9238     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9240     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9242     doc.SketchManager.InsertSketch True
9243     Set feature = NewestFeature()
9244     Remember "path", feature
9245     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
9246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9248     doc.ClearSelection2 True
9249     StartSketch "YZ", Nothing, 0.0#
9250     p = LocalPoint(0.0#, 0.0#, 0.0#)
9251     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.002#))
9252     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9254     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
9255     EndEntity
9256     Require segment, "Sketch entity creation failed"
9257     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9259     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9261     doc.SketchManager.InsertSketch True
9262     Set feature = NewestFeature()
9263     Remember "profile", feature
9264     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
9265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9267     doc.ClearSelection2 True
9268     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9270     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9271     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9273     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9275     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9276     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
9285     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
9286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9288     doc.ClearSelection2 True
9289     StartSketch "XY", Nothing, 0.0#
9290     p = LocalPoint(0.0#, 0.0#, 0.0#)
9291     q = LocalPoint(0.03#, 0.0#, 0.0#)
9292     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9293     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9295     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9296     EndEntity
9297     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9299     segment.ConstructionGeometry = False
9300     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9301     p = LocalPoint(0.03#, 0.0#, 0.0#)
9302     q = LocalPoint(0.04#, 0.01#, 0.0#)
9303     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
9304     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
9305     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
9307     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
9308     EndEntity
9309     Require segment, "Sketch entity creation failed"
9310     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
9311     p = LocalPoint(0.04#, 0.01#, 0.0#)
9312     q = LocalPoint(0.04#, 0.03#, 0.0#)
9313     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9314     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9316     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9317     EndEntity
9318     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9320     segment.ConstructionGeometry = False
9321     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9323     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9325     doc.SketchManager.InsertSketch True
9326     Set feature = NewestFeature()
9327     Remember "path", feature
9328     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
9329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9331     doc.ClearSelection2 True
9332     StartSketch "YZ", Nothing, 0.0#
9333     p = LocalPoint(0.0#, 0.0#, 0.0#)
9334     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
9335     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9337     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
9338     EndEntity
9339     Require segment, "Sketch entity creation failed"
9340     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9344     doc.SketchManager.InsertSketch True
9345     Set feature = NewestFeature()
9346     Remember "profile", feature
9347     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
9348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9350     doc.ClearSelection2 True
9351     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9353     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9354     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9356     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9358     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9359     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9368     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
9369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9371     doc.ClearSelection2 True
9372     StartSketch "XY", Nothing, 0.0#
9373     p = LocalPoint(0.0#, 0.0#, 0.0#)
9374     q = p
9375     p(0) = p(0) - 0.01#
9376     p(1) = p(1) - 0.01#
9377     q(0) = q(0) + 0.01#
9378     q(1) = q(1) + 0.01#
9379     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9380     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9382     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9383     EndEntity
9384     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9385     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9386     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9388     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9390     doc.SketchManager.InsertSketch True
9391     Set feature = NewestFeature()
9392     Remember "bottom", feature
9393     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
9394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9396     doc.ClearSelection2 True
9397     StartSketch "XY", Nothing, 0.03#
9398     p = LocalPoint(0.0#, 0.0#, 0.03#)
9399     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
9400     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9402     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
9403     EndEntity
9404     Require segment, "Sketch entity creation failed"
9405     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9407     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9409     doc.SketchManager.InsertSketch True
9410     Set feature = NewestFeature()
9411     Remember "top", feature
9412     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
9413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9415     doc.ClearSelection2 True
9416     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9418     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
9419     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9421     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
9423     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
9424     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9433     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
9434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9436     doc.ClearSelection2 True
9437     StartSketch "XY", Nothing, 0.0#
9438     p = LocalPoint(0.0#, 0.0#, 0.0#)
9439     q = p
9440     p(0) = p(0) - 0.01#
9441     p(1) = p(1) - 0.01#
9442     q(0) = q(0) + 0.01#
9443     q(1) = q(1) + 0.01#
9444     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9445     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9447     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9448     EndEntity
9449     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9450     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9451     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9453     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9455     doc.SketchManager.InsertSketch True
9456     Set feature = NewestFeature()
9457     Remember "bottom", feature
9458     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
9459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9461     doc.ClearSelection2 True
9462     StartSketch "XY", Nothing, 0.04#
9463     p = LocalPoint(0.0#, 0.0#, 0.04#)
9464     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
9465     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9467     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
9468     EndEntity
9469     Require segment, "Sketch entity creation failed"
9470     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9472     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9474     doc.SketchManager.InsertSketch True
9475     Set feature = NewestFeature()
9476     Remember "top", feature
9477     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
9478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9480     doc.ClearSelection2 True
9481     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9483     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
9484     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9486     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
9488     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
9489     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
9498     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
9499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9501     doc.ClearSelection2 True
9502     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
9504     Set feature = doc.FirstFeature()
9505     Remember "0", feature
9506     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
9507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9509     doc.ClearSelection2 True
9510     StartSketch "XY", Nothing, 0.0#
9511     p = LocalPoint(0.0#, 0.0#, 0.0#)
9512     q = p
9513     p(0) = p(0) - 0.01#
9514     p(1) = p(1) - 0.015#
9515     q(0) = q(0) + 0.01#
9516     q(1) = q(1) + 0.015#
9517     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9518     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9520     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9521     EndEntity
9522     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9523     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9524     Set widthDimension = lastDimension
9525     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9529     doc.SketchManager.InsertSketch True
9530     Set feature = NewestFeature()
9531     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
9532     Set widthDimension = Nothing
9533     Remember "1", feature
9534     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9537     doc.ClearSelection2 True
9538     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9540     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9542     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9543     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
9545     Set display = feature.GetFirstDisplayDimension()
9546     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
9548     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
9549     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
9558     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
9559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9561     doc.ClearSelection2 True
9562     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
9564     Set feature = doc.FirstFeature()
9565     Remember "0", feature
9566     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
9567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9569     doc.ClearSelection2 True
9570     StartSketch "XY", Nothing, 0.0#
9571     p = LocalPoint(0.0#, 0.0#, 0.0#)
9572     q = p
9573     p(0) = p(0) - 0.0125#
9574     p(1) = p(1) - 0.015#
9575     q(0) = q(0) + 0.0125#
9576     q(1) = q(1) + 0.015#
9577     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9578     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9580     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9581     EndEntity
9582     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9583     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9584     Set widthDimension = lastDimension
9585     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9589     doc.SketchManager.InsertSketch True
9590     Set feature = NewestFeature()
9591     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
9592     Set widthDimension = Nothing
9593     Remember "1", feature
9594     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9597     doc.ClearSelection2 True
9598     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9600     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9602     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9603     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
9605     Set display = feature.GetFirstDisplayDimension()
9606     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
9608     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
9609     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9616     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
9617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9619     doc.ClearSelection2 True
9620     StartSketch "XY", Nothing, 0.015#
9621     p = LocalPoint(0.0#, 0.0#, 0.015#)
9622     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
9623     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9625     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
9626     EndEntity
9627     Require segment, "Sketch entity creation failed"
9628     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9630     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9632     doc.SketchManager.InsertSketch True
9633     Set feature = NewestFeature()
9634     Remember "0", feature
9635     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9638     doc.ClearSelection2 True
9639     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9641     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9643     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9644     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9651     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
9652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9654     doc.ClearSelection2 True
9655     StartSketch "XY", Nothing, 0.02#
9656     p = LocalPoint(0.0#, 0.0#, 0.02#)
9657     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
9658     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9660     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
9661     EndEntity
9662     Require segment, "Sketch entity creation failed"
9663     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9665     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9667     doc.SketchManager.InsertSketch True
9668     Set feature = NewestFeature()
9669     Remember "0", feature
9670     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9673     doc.ClearSelection2 True
9674     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9676     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9678     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9679     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
9687     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
9688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9690     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
9692     doc.SketchManager.Insert3DSketch True
9693     p = Array(0.0#, 0.0#, 0.0#)
9694     q = Array(0.02#, 0.0#, 0.0#)
9695     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9696     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9698     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9699     EndEntity
9700     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9702     segment.ConstructionGeometry = False
9703     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9704     p = Array(0.02#, 0.0#, 0.0#)
9705     q = Array(0.02#, 0.02#, 0.01#)
9706     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9707     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9709     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9710     EndEntity
9711     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9713     segment.ConstructionGeometry = False
9714     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9716     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
9718     doc.SketchManager.Insert3DSketch True
9719     Set feature = NewestFeature()
9720     Remember "path", feature
9721     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
9722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9724     doc.ClearSelection2 True
9725     StartSketch "YZ", Nothing, 0.0#
9726     p = LocalPoint(0.0#, 0.0#, 0.0#)
9727     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
9728     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9730     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
9731     EndEntity
9732     Require segment, "Sketch entity creation failed"
9733     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9737     doc.SketchManager.InsertSketch True
9738     Set feature = NewestFeature()
9739     Remember "profile", feature
9740     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
9741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9743     doc.ClearSelection2 True
9744     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9746     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9747     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9749     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9751     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9752     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
9760     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
9761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9763     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
9765     doc.SketchManager.Insert3DSketch True
9766     p = Array(0.0#, 0.0#, 0.0#)
9767     q = Array(0.02#, 0.0#, 0.0#)
9768     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9769     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9771     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9772     EndEntity
9773     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9775     segment.ConstructionGeometry = False
9776     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9777     p = Array(0.02#, 0.0#, 0.0#)
9778     q = Array(0.02#, 0.02#, 0.015#)
9779     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9780     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9782     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9783     EndEntity
9784     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9786     segment.ConstructionGeometry = False
9787     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
9791     doc.SketchManager.Insert3DSketch True
9792     Set feature = NewestFeature()
9793     Remember "path", feature
9794     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
9795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9797     doc.ClearSelection2 True
9798     StartSketch "YZ", Nothing, 0.0#
9799     p = LocalPoint(0.0#, 0.0#, 0.0#)
9800     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
9801     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9803     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
9804     EndEntity
9805     Require segment, "Sketch entity creation failed"
9806     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9808     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9810     doc.SketchManager.InsertSketch True
9811     Set feature = NewestFeature()
9812     Remember "profile", feature
9813     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
9814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9816     doc.ClearSelection2 True
9817     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9819     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9820     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9822     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9824     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9825     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9834     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9837     doc.ClearSelection2 True
9838     StartSketch "XY", Nothing, 0.0#
9839     p = LocalPoint(0.0#, 0.0#, 0.0#)
9840     q = p
9841     p(0) = p(0) - 0.01#
9842     p(1) = p(1) - 0.015#
9843     q(0) = q(0) + 0.01#
9844     q(1) = q(1) + 0.015#
9845     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9846     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9848     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9849     EndEntity
9850     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9851     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9852     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9854     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9856     doc.SketchManager.InsertSketch True
9857     Set feature = NewestFeature()
9858     Remember "0", feature
9859     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9862     doc.ClearSelection2 True
9863     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9865     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9867     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9868     Remember "1", feature
9869     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
9870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9872     doc.ClearSelection2 True
9873     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9875     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9877     doc.GraphicsRedraw2
9878     Set feature = lastFeature
9879     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9888     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9891     doc.ClearSelection2 True
9892     StartSketch "XY", Nothing, 0.0#
9893     p = LocalPoint(0.0#, 0.0#, 0.0#)
9894     q = p
9895     p(0) = p(0) - 0.01#
9896     p(1) = p(1) - 0.015#
9897     q(0) = q(0) + 0.01#
9898     q(1) = q(1) + 0.015#
9899     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9900     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9902     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9903     EndEntity
9904     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9905     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9906     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9908     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9910     doc.SketchManager.InsertSketch True
9911     Set feature = NewestFeature()
9912     Remember "0", feature
9913     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9916     doc.ClearSelection2 True
9917     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9919     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9921     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9922     Remember "1", feature
9923     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
9924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9926     doc.ClearSelection2 True
9927     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9929     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9931     doc.GraphicsRedraw2
9932     Set feature = lastFeature
9933     Remember "2", feature
9934     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
9935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9937     doc.ClearSelection2 True
9938     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9940     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9942     doc.GraphicsRedraw2
9943     Set feature = lastFeature
9944     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9951     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9954     doc.ClearSelection2 True
9955     StartSketch "XY", Nothing, 0.0#
9956     p = LocalPoint(0.0#, 0.0#, 0.0#)
9957     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
9958     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9960     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
9961     EndEntity
9962     Require segment, "Sketch entity creation failed"
9963     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9965     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9967     doc.SketchManager.InsertSketch True
9968     Set feature = NewestFeature()
9969     Remember "0", feature
9970     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9973     doc.ClearSelection2 True
9974     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9976     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9978     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9979     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9987     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9990     doc.ClearSelection2 True
9991     StartSketch "XY", Nothing, 0.0#
9992     p = LocalPoint(0.0#, 0.0#, 0.0#)
9993     q = LocalPoint(0.1#, 0.06#, 0.0#)
9994     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9995     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9997     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9998     EndEntity
9999     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10000     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10001     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10003     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10005     doc.SketchManager.InsertSketch True
10006     Set feature = NewestFeature()
10007     Remember "0", feature
10008     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10011     doc.ClearSelection2 True
10012     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10013     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10021     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10024     doc.ClearSelection2 True
10025     StartSketch "XY", Nothing, 0.0#
10026     p = LocalPoint(0.0#, 0.0#, 0.0#)
10027     q = LocalPoint(0.1#, 0.06#, 0.0#)
10028     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10029     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10031     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10032     EndEntity
10033     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10034     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10035     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10037     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10039     doc.SketchManager.InsertSketch True
10040     Set feature = NewestFeature()
10041     Remember "0", feature
10042     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10045     doc.ClearSelection2 True
10046     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
10047     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10056     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10059     doc.ClearSelection2 True
10060     StartSketch "XY", Nothing, 0.0#
10061     p = LocalPoint(0.0#, 0.0#, 0.0#)
10062     q = LocalPoint(0.1#, 0.06#, 0.0#)
10063     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10064     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10066     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10067     EndEntity
10068     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10069     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10070     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10072     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10074     doc.SketchManager.InsertSketch True
10075     Set feature = NewestFeature()
10076     Remember "0", feature
10077     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10080     doc.ClearSelection2 True
10081     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10082     Remember "1", feature
10083     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10086     doc.ClearSelection2 True
10087     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10088     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10089     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10098     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10101     doc.ClearSelection2 True
10102     StartSketch "XY", Nothing, 0.0#
10103     p = LocalPoint(0.0#, 0.0#, 0.0#)
10104     q = LocalPoint(0.1#, 0.06#, 0.0#)
10105     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10106     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10108     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10109     EndEntity
10110     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10111     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10112     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10116     doc.SketchManager.InsertSketch True
10117     Set feature = NewestFeature()
10118     Remember "0", feature
10119     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10122     doc.ClearSelection2 True
10123     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10124     Remember "1", feature
10125     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10128     doc.ClearSelection2 True
10129     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10130     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10131     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10140     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10143     doc.ClearSelection2 True
10144     StartSketch "XY", Nothing, 0.0#
10145     p = LocalPoint(0.0#, 0.0#, 0.0#)
10146     q = LocalPoint(0.1#, 0.06#, 0.0#)
10147     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10148     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10150     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10151     EndEntity
10152     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10153     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10154     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10156     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10158     doc.SketchManager.InsertSketch True
10159     Set feature = NewestFeature()
10160     Remember "0", feature
10161     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10164     doc.ClearSelection2 True
10165     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10166     Remember "1", feature
10167     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10170     doc.ClearSelection2 True
10171     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10172     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10173     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10182     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10185     doc.ClearSelection2 True
10186     StartSketch "XY", Nothing, 0.0#
10187     p = LocalPoint(0.0#, 0.0#, 0.0#)
10188     q = LocalPoint(0.1#, 0.06#, 0.0#)
10189     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10190     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10192     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10193     EndEntity
10194     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10195     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10196     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10198     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10200     doc.SketchManager.InsertSketch True
10201     Set feature = NewestFeature()
10202     Remember "0", feature
10203     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10206     doc.ClearSelection2 True
10207     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10208     Remember "1", feature
10209     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10212     doc.ClearSelection2 True
10213     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10214     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10215     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10224     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10227     doc.ClearSelection2 True
10228     StartSketch "XY", Nothing, 0.0#
10229     p = LocalPoint(0.0#, 0.0#, 0.0#)
10230     q = LocalPoint(0.1#, 0.06#, 0.0#)
10231     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10232     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10234     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10235     EndEntity
10236     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10237     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10238     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10240     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10242     doc.SketchManager.InsertSketch True
10243     Set feature = NewestFeature()
10244     Remember "0", feature
10245     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10248     doc.ClearSelection2 True
10249     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10250     Remember "1", feature
10251     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10254     doc.ClearSelection2 True
10255     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10256     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10257     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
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
10294     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10297     doc.ClearSelection2 True
10298     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10299     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
10300     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10301     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
10311     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10314     doc.ClearSelection2 True
10315     StartSketch "XY", Nothing, 0.0#
10316     p = LocalPoint(0.0#, 0.0#, 0.0#)
10317     q = LocalPoint(0.1#, 0.06#, 0.0#)
10318     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10319     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10321     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10322     EndEntity
10323     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10324     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10325     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10329     doc.SketchManager.InsertSketch True
10330     Set feature = NewestFeature()
10331     Remember "0", feature
10332     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10335     doc.ClearSelection2 True
10336     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10337     Remember "1", feature
10338     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10341     doc.ClearSelection2 True
10342     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10343     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
10344     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10345     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10354     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10357     doc.ClearSelection2 True
10358     StartSketch "XY", Nothing, 0.0#
10359     p = LocalPoint(0.0#, 0.0#, 0.0#)
10360     q = LocalPoint(0.1#, 0.06#, 0.0#)
10361     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10362     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10364     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10365     EndEntity
10366     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10367     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10368     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10372     doc.SketchManager.InsertSketch True
10373     Set feature = NewestFeature()
10374     Remember "0", feature
10375     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10378     doc.ClearSelection2 True
10379     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10380     Remember "1", feature
10381     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10384     doc.ClearSelection2 True
10385     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10386     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#, 0)
10387     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10400     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10403     doc.ClearSelection2 True
10404     StartSketch "XY", Nothing, 0.0#
10405     p = LocalPoint(0.0#, 0.0#, 0.0#)
10406     q = LocalPoint(0.1#, 0.06#, 0.0#)
10407     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10408     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10410     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10411     EndEntity
10412     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10413     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10414     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10416     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10418     doc.SketchManager.InsertSketch True
10419     Set feature = NewestFeature()
10420     Remember "0", feature
10421     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10424     doc.ClearSelection2 True
10425     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10426     Remember "1", feature
10427     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 2, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""k_factor"": 0.3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10430     doc.ClearSelection2 True
10431     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10432     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)
10433     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10442     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10445     doc.ClearSelection2 True
10446     StartSketch "XY", Nothing, 0.0#
10447     p = LocalPoint(0.0#, 0.0#, 0.0#)
10448     q = LocalPoint(0.1#, 0.06#, 0.0#)
10449     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10450     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10452     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10453     EndEntity
10454     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10455     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10456     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10458     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10460     doc.SketchManager.InsertSketch True
10461     Set feature = NewestFeature()
10462     Remember "0", feature
10463     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10466     doc.ClearSelection2 True
10467     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10468     Remember "1", feature
10469     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10472     doc.ClearSelection2 True
10473     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10474     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10475     Set flangeEdges(0) = segment
10476     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10477     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10478     Set flangeEdges(1) = segment
10479     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10480     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10481     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
10482     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10491     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10494     doc.ClearSelection2 True
10495     StartSketch "XY", Nothing, 0.0#
10496     p = LocalPoint(0.0#, 0.0#, 0.0#)
10497     q = LocalPoint(0.1#, 0.06#, 0.0#)
10498     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10499     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10501     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10502     EndEntity
10503     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10504     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10505     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10507     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10509     doc.SketchManager.InsertSketch True
10510     Set feature = NewestFeature()
10511     Remember "0", feature
10512     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10515     doc.ClearSelection2 True
10516     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10517     Remember "1", feature
10518     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10521     doc.ClearSelection2 True
10522     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10523     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10524     Set flangeEdges(0) = segment
10525     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10526     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10527     Set flangeEdges(1) = segment
10528     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10529     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10530     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
10531     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10540     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10543     doc.ClearSelection2 True
10544     StartSketch "XY", Nothing, 0.0#
10545     p = LocalPoint(0.0#, 0.0#, 0.0#)
10546     q = LocalPoint(0.1#, 0.06#, 0.0#)
10547     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10548     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10550     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10551     EndEntity
10552     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10553     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10554     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10556     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10558     doc.SketchManager.InsertSketch True
10559     Set feature = NewestFeature()
10560     Remember "0", feature
10561     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10564     doc.ClearSelection2 True
10565     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10566     Remember "1", feature
10567     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10570     doc.ClearSelection2 True
10571     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10572     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10573     Set flangeEdges(0) = segment
10574     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10575     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10576     Set flangeEdges(1) = segment
10577     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10578     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10579     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
10580     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10589     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10592     doc.ClearSelection2 True
10593     StartSketch "XY", Nothing, 0.0#
10594     p = LocalPoint(0.0#, 0.0#, 0.0#)
10595     q = LocalPoint(0.1#, 0.06#, 0.0#)
10596     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10597     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10599     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10600     EndEntity
10601     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10602     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10603     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10605     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10607     doc.SketchManager.InsertSketch True
10608     Set feature = NewestFeature()
10609     Remember "0", feature
10610     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10613     doc.ClearSelection2 True
10614     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10615     Remember "1", feature
10616     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10619     doc.ClearSelection2 True
10620     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10621     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10622     Set flangeEdges(0) = segment
10623     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10624     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10625     Set flangeEdges(1) = segment
10626     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10627     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10628     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
10629     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10638     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10641     doc.ClearSelection2 True
10642     StartSketch "XY", Nothing, 0.0#
10643     p = LocalPoint(0.0#, 0.0#, 0.0#)
10644     q = LocalPoint(0.1#, 0.06#, 0.0#)
10645     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10649     EndEntity
10650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10656     doc.SketchManager.InsertSketch True
10657     Set feature = NewestFeature()
10658     Remember "0", feature
10659     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10662     doc.ClearSelection2 True
10663     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10664     Remember "1", feature
10665     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10668     doc.ClearSelection2 True
10669     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10670     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10671     Set flangeEdges(0) = segment
10672     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10673     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10674     Set flangeEdges(1) = segment
10675     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10676     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#, 0)
10677     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
10678     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10687     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10690     doc.ClearSelection2 True
10691     StartSketch "XY", Nothing, 0.0#
10692     p = LocalPoint(0.0#, 0.0#, 0.0#)
10693     q = LocalPoint(0.1#, 0.06#, 0.0#)
10694     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10695     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10697     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10698     EndEntity
10699     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10700     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10701     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10703     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10705     doc.SketchManager.InsertSketch True
10706     Set feature = NewestFeature()
10707     Remember "0", feature
10708     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10711     doc.ClearSelection2 True
10712     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10713     Remember "1", feature
10714     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10717     doc.ClearSelection2 True
10718     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10719     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10720     Set flangeEdges(0) = segment
10721     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10722     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10723     Set flangeEdges(1) = segment
10724     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10725     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#, 0)
10726     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
10727     Remember "2", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10736     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10739     doc.ClearSelection2 True
10740     StartSketch "XY", Nothing, 0.0#
10741     p = LocalPoint(0.0#, 0.0#, 0.0#)
10742     q = LocalPoint(0.1#, 0.06#, 0.0#)
10743     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10744     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10746     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10747     EndEntity
10748     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10749     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10750     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10754     doc.SketchManager.InsertSketch True
10755     Set feature = NewestFeature()
10756     Remember "0", feature
10757     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10760     doc.ClearSelection2 True
10761     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10762     Remember "1", feature
10763     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10766     doc.ClearSelection2 True
10767     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10768     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10769     Remember "2", feature
10770     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10773     doc.ClearSelection2 True
10774     p = Array(0.05#, 0.06#, 0.022#)
10775     p(2) = FlangeTop(p(2), 2, 1)
10776     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
10777     Remember "3", feature
End Sub

Private Sub Build57()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10786     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10789     doc.ClearSelection2 True
10790     StartSketch "XY", Nothing, 0.0#
10791     p = LocalPoint(0.0#, 0.0#, 0.0#)
10792     q = LocalPoint(0.1#, 0.06#, 0.0#)
10793     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10794     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10796     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10797     EndEntity
10798     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10799     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10800     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10802     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10804     doc.SketchManager.InsertSketch True
10805     Set feature = NewestFeature()
10806     Remember "0", feature
10807     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10810     doc.ClearSelection2 True
10811     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10812     Remember "1", feature
10813     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10816     doc.ClearSelection2 True
10817     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10818     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10819     Remember "2", feature
10820     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10823     doc.ClearSelection2 True
10824     p = Array(0.05#, 0.06#, 0.022#)
10825     p(2) = FlangeTop(p(2), 2, 1)
10826     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
10827     Remember "3", feature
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
10848     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10851     doc.ClearSelection2 True
10852     StartSketch "XY", Nothing, 0.0#
10853     p = LocalPoint(0.0#, 0.0#, 0.0#)
10854     q = LocalPoint(0.1#, 0.06#, 0.0#)
10855     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10856     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10858     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10859     EndEntity
10860     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10861     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10862     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10864     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10866     doc.SketchManager.InsertSketch True
10867     Set feature = NewestFeature()
10868     Remember "0", feature
10869     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10872     doc.ClearSelection2 True
10873     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10874     Remember "1", feature
10875     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10878     doc.ClearSelection2 True
10879     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10880     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10881     Remember "2", feature
10882     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10885     doc.ClearSelection2 True
10886     p = Array(0.05#, 0.06#, 0.022#)
10887     p(2) = FlangeTop(p(2), 2, 1)
10888     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
10889     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10898     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10901     doc.ClearSelection2 True
10902     StartSketch "XY", Nothing, 0.0#
10903     p = LocalPoint(0.0#, 0.0#, 0.0#)
10904     q = LocalPoint(0.1#, 0.06#, 0.0#)
10905     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10906     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10908     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10909     EndEntity
10910     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10911     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10912     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10914     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10916     doc.SketchManager.InsertSketch True
10917     Set feature = NewestFeature()
10918     Remember "0", feature
10919     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10922     doc.ClearSelection2 True
10923     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10924     Remember "1", feature
10925     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10928     doc.ClearSelection2 True
10929     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10930     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
10931     Remember "2", feature
10932     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10935     doc.ClearSelection2 True
10936     p = Array(0.05#, 0.06#, 0.022#)
10937     p(2) = FlangeTop(p(2), 2, 1)
10938     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
10939     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
10948     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
10949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10951     doc.ClearSelection2 True
10952     StartSketch "XY", Nothing, 0.0#
10953     p = LocalPoint(0.0#, 0.0#, 0.0#)
10954     q = LocalPoint(0.1#, 0.06#, 0.0#)
10955     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
10956     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
10958     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
10959     EndEntity
10960     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
10961     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
10962     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
10964     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10966     doc.SketchManager.InsertSketch True
10967     Set feature = NewestFeature()
10968     Remember "0", feature
10969     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10972     doc.ClearSelection2 True
10973     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
10974     Remember "1", feature
10975     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10978     doc.ClearSelection2 True
10979     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
10980     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
10981     Set flangeEdges(0) = segment
10982     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10983     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
10984     Set flangeEdges(1) = segment
10985     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
10986     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
10987     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
10988     Remember "2", feature
10989     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
10990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10992     doc.ClearSelection2 True
10993     Set feature = FoldedFlatPattern()
10994     Remember "3", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11003     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11006     doc.ClearSelection2 True
11007     StartSketch "XY", Nothing, 0.0#
11008     p = LocalPoint(0.0#, 0.0#, 0.0#)
11009     q = LocalPoint(0.1#, 0.06#, 0.0#)
11010     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11011     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11013     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11014     EndEntity
11015     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11016     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11017     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11019     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11021     doc.SketchManager.InsertSketch True
11022     Set feature = NewestFeature()
11023     Remember "0", feature
11024     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11027     doc.ClearSelection2 True
11028     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11029     Remember "1", feature
11030     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11033     doc.ClearSelection2 True
11034     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
11035     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#, 0)
11036     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11045     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11048     doc.ClearSelection2 True
11049     StartSketch "XY", Nothing, 0.0#
11050     p = LocalPoint(0.0#, 0.0#, 0.0#)
11051     q = LocalPoint(0.1#, 0.06#, 0.0#)
11052     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11053     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11055     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11056     EndEntity
11057     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11058     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11059     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11061     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11063     doc.SketchManager.InsertSketch True
11064     Set feature = NewestFeature()
11065     Remember "0", feature
11066     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11069     doc.ClearSelection2 True
11070     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11071     Remember "1", feature
11072     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11075     doc.ClearSelection2 True
11076     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
11077     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
11078     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11087     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11090     doc.ClearSelection2 True
11091     StartSketch "XY", Nothing, 0.0#
11092     p = LocalPoint(0.0#, 0.0#, 0.0#)
11093     q = LocalPoint(0.1#, 0.06#, 0.0#)
11094     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11095     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11097     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11098     EndEntity
11099     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11100     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11101     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11103     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11105     doc.SketchManager.InsertSketch True
11106     Set feature = NewestFeature()
11107     Remember "0", feature
11108     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11111     doc.ClearSelection2 True
11112     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11113     Remember "1", feature
11114     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11117     doc.ClearSelection2 True
11118     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
11119     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
11120     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11129     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11132     doc.ClearSelection2 True
11133     StartSketch "XY", Nothing, 0.0#
11134     p = LocalPoint(0.0#, 0.0#, 0.0#)
11135     q = LocalPoint(0.1#, 0.06#, 0.0#)
11136     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11137     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11139     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11140     EndEntity
11141     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11142     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11143     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11147     doc.SketchManager.InsertSketch True
11148     Set feature = NewestFeature()
11149     Remember "0", feature
11150     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11153     doc.ClearSelection2 True
11154     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11155     Remember "1", feature
11156     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11159     doc.ClearSelection2 True
11160     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
11161     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0)
11162     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11170     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11173     doc.ClearSelection2 True
11174     StartSketch "XY", Nothing, 0.0#
11175     p = LocalPoint(0.0#, 0.0#, 0.0#)
11176     q = LocalPoint(0.1#, 0.06#, 0.0#)
11177     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11178     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11180     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11181     EndEntity
11182     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11183     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11184     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11186     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11188     doc.SketchManager.InsertSketch True
11189     Set feature = NewestFeature()
11190     Remember "0", feature
11191     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11194     doc.ClearSelection2 True
11195     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11196     Remember "1", feature
11197     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
11202     doc.ClearSelection2 True
11203     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
11204     Set feature = BreakCornerFeature(0.003#)
11205     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11213     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11216     doc.ClearSelection2 True
11217     StartSketch "XY", Nothing, 0.0#
11218     p = LocalPoint(0.0#, 0.0#, 0.0#)
11219     q = LocalPoint(0.1#, 0.06#, 0.0#)
11220     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11221     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11223     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11224     EndEntity
11225     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11226     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11227     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11229     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11231     doc.SketchManager.InsertSketch True
11232     Set feature = NewestFeature()
11233     Remember "0", feature
11234     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11237     doc.ClearSelection2 True
11238     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11239     Remember "1", feature
11240     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11243     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
11245     doc.ClearSelection2 True
11246     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
11247     Set feature = BreakCornerFeature(0.005#)
11248     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
11256     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11259     doc.ClearSelection2 True
11260     StartSketch "XY", Nothing, 0.0#
11261     p = LocalPoint(0.0#, 0.0#, 0.0#)
11262     q = LocalPoint(0.1#, 0.06#, 0.0#)
11263     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11264     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11266     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11267     EndEntity
11268     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11269     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11270     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11274     doc.SketchManager.InsertSketch True
11275     Set feature = NewestFeature()
11276     Remember "0", feature
11277     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11280     doc.ClearSelection2 True
11281     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11282     Remember "1", feature
11283     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11286     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
11288     doc.ClearSelection2 True
11289     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
11290     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
11291     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
11292     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
11293     Set feature = BreakCornerFeature(0.003#)
11294     Remember "2", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11303     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11306     doc.ClearSelection2 True
11307     StartSketch "XY", Nothing, 0.0#
11308     p = LocalPoint(0.0#, 0.0#, 0.0#)
11309     q = LocalPoint(0.1#, 0.06#, 0.0#)
11310     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11311     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11313     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11314     EndEntity
11315     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11316     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11317     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11321     doc.SketchManager.InsertSketch True
11322     Set feature = NewestFeature()
11323     Remember "0", feature
11324     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11327     doc.ClearSelection2 True
11328     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11329     Remember "1", feature
11330     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11333     doc.ClearSelection2 True
11334     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
11335     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11337     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11338     Remember "hole", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
11349     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11352     doc.ClearSelection2 True
11353     StartSketch "XY", Nothing, 0.0#
11354     p = LocalPoint(0.0#, 0.0#, 0.0#)
11355     q = LocalPoint(0.1#, 0.06#, 0.0#)
11356     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11357     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11359     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11360     EndEntity
11361     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11362     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11363     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11365     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11367     doc.SketchManager.InsertSketch True
11368     Set feature = NewestFeature()
11369     Remember "0", feature
11370     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11373     doc.ClearSelection2 True
11374     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11375     Remember "1", feature
11376     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11379     doc.ClearSelection2 True
11380     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
11381     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11383     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11384     Remember "hole", feature
11385     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
11386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11388     doc.ClearSelection2 True
11389     Set axis1 = WorldAxis(1, 0, 0)
11390     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11392     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11394     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11396     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
11397     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11399     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11401     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
11402     Remember "pattern", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
11413     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11416     doc.ClearSelection2 True
11417     StartSketch "XY", Nothing, 0.0#
11418     p = LocalPoint(0.0#, 0.0#, 0.0#)
11419     q = LocalPoint(0.1#, 0.06#, 0.0#)
11420     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11421     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11423     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11424     EndEntity
11425     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11426     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11427     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11431     doc.SketchManager.InsertSketch True
11432     Set feature = NewestFeature()
11433     Remember "0", feature
11434     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11437     doc.ClearSelection2 True
11438     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11439     Remember "1", feature
11440     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11443     doc.ClearSelection2 True
11444     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
11445     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11447     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11448     Remember "hole", feature
11449     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
11450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11452     doc.ClearSelection2 True
11453     Set axis1 = WorldAxis(1, 0, 0)
11454     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11456     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11458     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11460     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
11461     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11463     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11465     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
11466     Remember "pattern", feature
11467     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
11468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11470     doc.ClearSelection2 True
11471     Set feature = ReferencePlane("YZ", 0.05#)
11472     Remember "4", feature
11473     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
11474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11476     doc.ClearSelection2 True
11477     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
11479     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11481     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
11482     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11484     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
11485     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11487     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
11489     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
11490     Remember "5", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
11501     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
11502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11504     doc.ClearSelection2 True
11505     StartSketch "XY", Nothing, 0.0#
11506     p = LocalPoint(0.0#, 0.0#, 0.0#)
11507     q = LocalPoint(0.1#, 0.06#, 0.0#)
11508     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11509     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
11511     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
11512     EndEntity
11513     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
11514     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
11515     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
11517     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11519     doc.SketchManager.InsertSketch True
11520     Set feature = NewestFeature()
11521     Remember "0", feature
11522     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11525     doc.ClearSelection2 True
11526     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
11527     Remember "1", feature
11528     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11531     doc.ClearSelection2 True
11532     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
11533     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11535     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11536     Remember "hole", feature
11537     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
11538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11540     doc.ClearSelection2 True
11541     Set axis1 = WorldAxis(1, 0, 0)
11542     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
11544     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11546     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11548     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
11549     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11551     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
11553     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
11554     Remember "pattern", feature
11555     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
11556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11558     doc.ClearSelection2 True
11559     Set feature = ReferencePlane("YZ", 0.05#)
11560     Remember "4", feature
11561     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
11562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11564     doc.ClearSelection2 True
11565     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
11567     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11569     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
11570     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11572     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
11573     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11575     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
11577     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
11578     Remember "5", feature
11579     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
11580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11582     doc.ClearSelection2 True
11583     Set feature = FoldedFlatPattern()
11584     Remember "6", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
11590     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11593     doc.ClearSelection2 True
11594     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11595     Set feature = InsertComponent("P01a", "block", transform, True)
11596     Remember "0", feature
11597     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11600     doc.ClearSelection2 True
11601     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11602     Set feature = InsertComponent("P02a", "ring", transform, False)
11603     Remember "1", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
11609     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11612     doc.ClearSelection2 True
11613     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11614     Set feature = InsertComponent("P01a", "block", transform, True)
11615     Remember "0", feature
11616     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11619     doc.ClearSelection2 True
11620     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11621     Set feature = InsertComponent("P02a", "ring", transform, False)
11622     Remember "1", feature
11623     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
11624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11626     doc.ClearSelection2 True
11627     Set feature = components("block")
11628     Ground feature, False
11629     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
11635     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11638     doc.ClearSelection2 True
11639     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11640     Set feature = InsertComponent("P01a", "block", transform, True)
11641     Remember "0", feature
11642     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11645     doc.ClearSelection2 True
11646     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11647     Set feature = InsertComponent("P02a", "ring", transform, False)
11648     Remember "1", feature
11649     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
11650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11652     doc.ClearSelection2 True
11653     Set feature = components("ring")
11654     Ground feature, True
11655     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
11661     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11664     doc.ClearSelection2 True
11665     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11666     Set feature = InsertComponent("P01a", "block", transform, True)
11667     Remember "0", feature
11668     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11671     doc.ClearSelection2 True
11672     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11673     Set feature = InsertComponent("P02a", "ring", transform, False)
11674     Remember "1", feature
11675     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
11676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11678     doc.ClearSelection2 True
11679     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
11681     feature.Visible = 0
11682     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
11688     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11691     doc.ClearSelection2 True
11692     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11693     Set feature = InsertComponent("P01a", "block", transform, True)
11694     Remember "0", feature
11695     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11698     doc.ClearSelection2 True
11699     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11700     Set feature = InsertComponent("P02a", "ring", transform, False)
11701     Remember "1", feature
11702     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
11703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11705     doc.ClearSelection2 True
11706     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
11708     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
11709     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
11715     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11718     doc.ClearSelection2 True
11719     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11720     Set feature = InsertComponent("P01a", "block", transform, True)
11721     Remember "0", feature
11722     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11725     doc.ClearSelection2 True
11726     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11727     Set feature = InsertComponent("P02a", "ring", transform, False)
11728     Remember "1", feature
11729     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11732     doc.ClearSelection2 True
11733     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11735     doc.ClearSelection2 True
11736     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
11737     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11738     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11739     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
11745     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11748     doc.ClearSelection2 True
11749     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11750     Set feature = InsertComponent("P01a", "block", transform, True)
11751     Remember "0", feature
11752     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11755     doc.ClearSelection2 True
11756     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11757     Set feature = InsertComponent("P02a", "ring", transform, False)
11758     Remember "1", feature
11759     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11762     doc.ClearSelection2 True
11763     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11765     doc.ClearSelection2 True
11766     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
11767     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
11768     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11769     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
11775     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11778     doc.ClearSelection2 True
11779     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11780     Set feature = InsertComponent("P01a", "block", transform, True)
11781     Remember "0", feature
11782     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11785     doc.ClearSelection2 True
11786     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11787     Set feature = InsertComponent("P02a", "ring", transform, False)
11788     Remember "1", feature
11789     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11792     doc.ClearSelection2 True
11793     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11795     doc.ClearSelection2 True
11796     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
11797     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
11798     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11799     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
11805     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11808     doc.ClearSelection2 True
11809     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11810     Set feature = InsertComponent("P01a", "block", transform, True)
11811     Remember "0", feature
11812     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11815     doc.ClearSelection2 True
11816     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11817     Set feature = InsertComponent("P02a", "ring", transform, False)
11818     Remember "1", feature
11819     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11822     doc.ClearSelection2 True
11823     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11825     doc.ClearSelection2 True
11826     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
11827     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
11828     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11829     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
11835     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11838     doc.ClearSelection2 True
11839     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11840     Set feature = InsertComponent("P01a", "block", transform, True)
11841     Remember "0", feature
11842     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11845     doc.ClearSelection2 True
11846     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11847     Set feature = InsertComponent("P02a", "ring", transform, False)
11848     Remember "1", feature
11849     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11852     doc.ClearSelection2 True
11853     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11855     doc.ClearSelection2 True
11856     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
11857     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
11858     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
11859     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
11865     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11868     doc.ClearSelection2 True
11869     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11870     Set feature = InsertComponent("P01a", "block", transform, True)
11871     Remember "0", feature
11872     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11875     doc.ClearSelection2 True
11876     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
11877     Set feature = InsertComponent("P02a", "ring", transform, False)
11878     Remember "1", feature
11879     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11882     doc.ClearSelection2 True
11883     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11885     doc.ClearSelection2 True
11886     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
11887     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
11888     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
11889     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
11895     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11898     doc.ClearSelection2 True
11899     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11900     Set feature = InsertComponent("P03a", "P03a", transform, True)
11901     Remember "0", feature
11902     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11905     doc.ClearSelection2 True
11906     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11907     Set feature = InsertComponent("P16a", "P16a", transform, False)
11908     Remember "1", feature
11909     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11912     doc.ClearSelection2 True
11913     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11915     doc.ClearSelection2 True
11916     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11917     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11918     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11919     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11921     doc.ClearSelection2 True
11922     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11923     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11924     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11925     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
11931     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11934     doc.ClearSelection2 True
11935     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11936     Set feature = InsertComponent("P03a", "P03a", transform, True)
11937     Remember "0", feature
11938     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11941     doc.ClearSelection2 True
11942     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11943     Set feature = InsertComponent("P16a", "P16a", transform, False)
11944     Remember "1", feature
11945     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11948     doc.ClearSelection2 True
11949     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11951     doc.ClearSelection2 True
11952     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11953     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11954     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11955     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
11957     doc.ClearSelection2 True
11958     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
11959     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
11960     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
11961     Remember "2", feature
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
11973     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11976     doc.ClearSelection2 True
11977     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11978     Set feature = InsertComponent("P01a", "P01a", transform, True)
11979     Remember "0", feature
11980     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11983     doc.ClearSelection2 True
11984     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
11985     Set feature = InsertComponent("P16a", "P16a", transform, False)
11986     Remember "1", feature
11987     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
11988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11990     doc.ClearSelection2 True
11991     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
11992     tangentTry = 0
11993     tangentAlign = 1
11994     tangentLog = ""
11995     Do
    stepLabel = currentIdentity & ": ClearSelection2"
11997         doc.ClearSelection2 True
11998         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
11999         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12000         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12001         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
12002         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
12003         If tangentOk Then Exit Do
12004         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
12005         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12007         doc.EditUndo2 1
12008         tangentAlign = 1 - tangentAlign
12009         tangentTry = tangentTry + 1
    Loop
12011     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
12012     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
12013     Remember "2", feature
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
12025     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12028     doc.ClearSelection2 True
12029     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12030     Set feature = InsertComponent("P01a", "P01a", transform, True)
12031     Remember "0", feature
12032     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12035     doc.ClearSelection2 True
12036     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12037     Set feature = InsertComponent("P16a", "P16a", transform, False)
12038     Remember "1", feature
12039     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12042     doc.ClearSelection2 True
12043     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
12044     tangentTry = 0
12045     tangentAlign = 0
12046     tangentLog = ""
12047     Do
    stepLabel = currentIdentity & ": ClearSelection2"
12049         doc.ClearSelection2 True
12050         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
12051         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12052         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12053         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
12054         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
12055         If tangentOk Then Exit Do
12056         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
12057         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12059         doc.EditUndo2 1
12060         tangentAlign = 1 - tangentAlign
12061         tangentTry = tangentTry + 1
    Loop
12063     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
12064     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
12065     Remember "2", feature
End Sub

Private Sub Build90()
    Dim feature As Object
    Dim transform As Variant
12071     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12074     doc.ClearSelection2 True
12075     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12076     Set feature = InsertComponent("P01a", "block", transform, True)
12077     Remember "0", feature
12078     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12081     doc.ClearSelection2 True
12082     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12083     Set feature = InsertComponent("P02a", "ring", transform, False)
12084     Remember "1", feature
12085     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
12086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12088     doc.ClearSelection2 True
12089     Set feature = ComponentPattern("ring", False, Array(1, 0, 0), 3, 0.07#, Array(0, 1, 0), 1, 0.07#)
12090     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
12096     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12099     doc.ClearSelection2 True
12100     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12101     Set feature = InsertComponent("P01a", "block", transform, True)
12102     Remember "0", feature
12103     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12106     doc.ClearSelection2 True
12107     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12108     Set feature = InsertComponent("P02a", "ring", transform, False)
12109     Remember "1", feature
12110     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
12111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12113     doc.ClearSelection2 True
12114     Set feature = ComponentPattern("ring", False, Array(1, 0, 0), 4, 0.07#, Array(0, 1, 0), 1, 0.07#)
12115     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
12121     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12124     doc.ClearSelection2 True
12125     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12126     Set feature = InsertComponent("P01a", "block", transform, True)
12127     Remember "0", feature
12128     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12131     doc.ClearSelection2 True
12132     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12133     Set feature = InsertComponent("P02a", "ring", transform, False)
12134     Remember "1", feature
12135     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
12136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12138     doc.ClearSelection2 True
12139     AddConfigurationState "second", Array("ring"), "master"
12140     Set feature = lastFeature
12141     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
12147     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12150     doc.ClearSelection2 True
12151     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12152     Set feature = InsertComponent("P01a", "block", transform, True)
12153     Remember "0", feature
12154     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12157     doc.ClearSelection2 True
12158     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12159     Set feature = InsertComponent("P02a", "ring", transform, False)
12160     Remember "1", feature
12161     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
12162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12164     doc.ClearSelection2 True
12165     AddConfigurationState "second", Array("ring"), "second"
12166     Set feature = lastFeature
12167     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
12173     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12176     doc.ClearSelection2 True
12177     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12178     Set feature = InsertComponent("P01a", "block", transform, True)
12179     Remember "0", feature
12180     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12183     doc.ClearSelection2 True
12184     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12185     Set feature = InsertComponent("P02a", "ring", transform, False)
12186     Remember "1", feature
12187     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
12188     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12190     doc.ClearSelection2 True
12191     AddDisplayStateState "View1", Array("ring"), "Default"
12192     Set feature = lastFeature
12193     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim transform As Variant
12199     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12202     doc.ClearSelection2 True
12203     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12204     Set feature = InsertComponent("P01a", "block", transform, True)
12205     Remember "0", feature
12206     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12209     doc.ClearSelection2 True
12210     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12211     Set feature = InsertComponent("P02a", "ring", transform, False)
12212     Remember "1", feature
12213     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
12214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12216     doc.ClearSelection2 True
12217     AddDisplayStateState "View1", Array("ring"), "View1"
12218     Set feature = lastFeature
12219     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
12226     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12229     doc.ClearSelection2 True
12230     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12231     Set feature = InsertComponent("P01a", "block", transform, True)
12232     Remember "0", feature
12233     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12236     doc.ClearSelection2 True
12237     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12238     Set feature = InsertComponent("P02a", "ring", transform, False)
12239     Remember "1", feature
12240     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
12241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12243     doc.ClearSelection2 True
12244     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
12246     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
12248     doc.GraphicsRedraw2
12249     Set feature = lastFeature
12250     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
12257     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12260     doc.ClearSelection2 True
12261     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12262     Set feature = InsertComponent("P01a", "block", transform, True)
12263     Remember "0", feature
12264     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12267     doc.ClearSelection2 True
12268     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
12269     Set feature = InsertComponent("P02a", "ring", transform, False)
12270     Remember "1", feature
12271     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
12272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12274     doc.ClearSelection2 True
12275     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
12277     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
12279     doc.GraphicsRedraw2
12280     Set feature = lastFeature
12281     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim transform As Variant
12287     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12290     doc.ClearSelection2 True
12291     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12292     Set feature = InsertComponent("P01a", "block", transform, True)
12293     Remember "0", feature
12294     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12297     doc.ClearSelection2 True
12298     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
12299     Set feature = InsertComponent("P01a", "block2", transform, False)
12300     Remember "1", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim transform As Variant
12306     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12309     doc.ClearSelection2 True
12310     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12311     Set feature = InsertComponent("P01a", "block", transform, True)
12312     Remember "0", feature
12313     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 20], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""X"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12316     doc.ClearSelection2 True
12317     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.04#, 0.0#, 0.02#, 1, 0, 0, 0)
12318     Set feature = InsertComponent("P01a", "block2", transform, False)
12319     Remember "1", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim transform As Variant
12325     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12328     doc.ClearSelection2 True
12329     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12330     Set feature = InsertComponent("P01a", "block", transform, True)
12331     Remember "0", feature
12332     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Y"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12335     doc.ClearSelection2 True
12336     transform = Array(0.0#, 0.0#, -1.0#, 0.0#, 1.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
12337     Set feature = InsertComponent("P01a", "block2", transform, False)
12338     Remember "1", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim transform As Variant
12344     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12347     doc.ClearSelection2 True
12348     BeginSubassembly "A12-sub"
12349     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12352     doc.ClearSelection2 True
12353     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12354     Set feature = InsertComponent("P01a", "block", transform, True)
12355     Remember "0", feature
12356     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12359     doc.ClearSelection2 True
12360     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12361     Set feature = InsertComponent("P16a", "pin", transform, True)
12362     Remember "1", feature
12363     EndSubassembly "A12-sub"
12364     Set feature = doc
12365     Remember "0", feature
12366     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12369     doc.ClearSelection2 True
12370     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12371     Set feature = InsertComponent("P02a", "ring", transform, True)
12372     Remember "1", feature
12373     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12376     doc.ClearSelection2 True
12377     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
12378     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
12379     Remember "2", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim transform As Variant
12385     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12388     doc.ClearSelection2 True
12389     BeginSubassembly "A12-sub"
12390     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12391     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12393     doc.ClearSelection2 True
12394     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12395     Set feature = InsertComponent("P01a", "block", transform, True)
12396     Remember "0", feature
12397     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12400     doc.ClearSelection2 True
12401     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12402     Set feature = InsertComponent("P16a", "pin", transform, True)
12403     Remember "1", feature
12404     EndSubassembly "A12-sub"
12405     Set feature = doc
12406     Remember "0", feature
12407     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12410     doc.ClearSelection2 True
12411     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12412     Set feature = InsertComponent("P02a", "ring", transform, True)
12413     Remember "1", feature
12414     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": true, ""name"": ""sub""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12417     doc.ClearSelection2 True
12418     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
12419     Set feature = InsertSubassembly("A12-sub", "sub", transform, True)
12420     Remember "2", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim transform As Variant
12426     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A12-sub"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12429     doc.ClearSelection2 True
12430     BeginSubassembly "A12-sub"
12431     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12434     doc.ClearSelection2 True
12435     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12436     Set feature = InsertComponent("P01a", "block", transform, True)
12437     Remember "0", feature
12438     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12441     doc.ClearSelection2 True
12442     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12443     Set feature = InsertComponent("P16a", "pin", transform, True)
12444     Remember "1", feature
12445     EndSubassembly "A12-sub"
12446     Set feature = doc
12447     Remember "0", feature
12448     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12451     doc.ClearSelection2 True
12452     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12453     Set feature = InsertComponent("P02a", "ring", transform, True)
12454     Remember "1", feature
12455     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A12-sub"", ""at"": [60, 0, 0], ""grounded"": false, ""name"": ""sub"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12458     doc.ClearSelection2 True
12459     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
12460     Set feature = InsertSubassembly("A12-sub", "sub", transform, False)
12461     Remember "2", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim transform As Variant
12467     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12470     doc.ClearSelection2 True
12471     BeginSubassembly "A13-pair"
12472     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12475     doc.ClearSelection2 True
12476     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12477     Set feature = InsertComponent("P01a", "block", transform, True)
12478     Remember "0", feature
12479     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12482     doc.ClearSelection2 True
12483     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12484     Set feature = InsertComponent("P16a", "pin", transform, True)
12485     Remember "1", feature
12486     EndSubassembly "A13-pair"
12487     Set feature = doc
12488     Remember "0", feature
12489     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12492     doc.ClearSelection2 True
12493     BeginSubassembly "A13-mid"
12494     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12497     doc.ClearSelection2 True
12498     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12499     Set feature = InsertComponent("P02a", "ring", transform, True)
12500     Remember "0", feature
12501     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12504     doc.ClearSelection2 True
12505     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12506     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
12507     Remember "1", feature
12508     EndSubassembly "A13-mid"
12509     Set feature = doc
12510     Remember "1", feature
12511     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12514     doc.ClearSelection2 True
12515     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12516     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
12517     Remember "2", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim transform As Variant
12523     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12526     doc.ClearSelection2 True
12527     BeginSubassembly "A13-pair"
12528     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12531     doc.ClearSelection2 True
12532     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12533     Set feature = InsertComponent("P01a", "block", transform, True)
12534     Remember "0", feature
12535     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": true, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12538     doc.ClearSelection2 True
12539     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12540     Set feature = InsertComponent("P16a", "pin", transform, True)
12541     Remember "1", feature
12542     EndSubassembly "A13-pair"
12543     Set feature = doc
12544     Remember "0", feature
12545     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A13-mid"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
12546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12548     doc.ClearSelection2 True
12549     BeginSubassembly "A13-mid"
12550     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12553     doc.ClearSelection2 True
12554     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12555     Set feature = InsertComponent("P02a", "ring", transform, True)
12556     Remember "0", feature
12557     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A13-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12558     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12560     doc.ClearSelection2 True
12561     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12562     Set feature = InsertSubassembly("A13-pair", "pair", transform, True)
12563     Remember "1", feature
12564     EndSubassembly "A13-mid"
12565     Set feature = doc
12566     Remember "1", feature
12567     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""mid""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12570     doc.ClearSelection2 True
12571     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12572     Set feature = InsertSubassembly("A13-mid", "mid", transform, True)
12573     Remember "2", feature
12574     apiInputs = "op=3 inputs(mm)={""insert"": {""assembly"": ""A13-mid"", ""at"": [80, 0, 0], ""grounded"": false, ""name"": ""mid2"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12575     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12577     doc.ClearSelection2 True
12578     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.08#, 0.0#, 0.0#, 1, 0, 0, 0)
12579     Set feature = InsertSubassembly("A13-mid", "mid2", transform, False)
12580     Remember "3", feature
End Sub

Private Sub Build106()
    Dim feature As Object
    Dim transform As Variant
12586     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12589     doc.ClearSelection2 True
12590     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12591     Set feature = InsertComponent("P01a", "block", transform, True)
12592     Remember "0", feature
12593     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12596     doc.ClearSelection2 True
12597     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12598     Set feature = InsertComponent("P01a", "block2", transform, False)
12599     Remember "1", feature
12600     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12601     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12603     doc.ClearSelection2 True
12604     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12606     doc.ClearSelection2 True
12607     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12608     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12609     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12610     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
12611     Remember "2", feature
12612     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12615     doc.ClearSelection2 True
12616     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12618     doc.ClearSelection2 True
12619     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12620     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12621     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12622     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
12623     Remember "3", feature
12624     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12627     doc.ClearSelection2 True
12628     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12630     doc.ClearSelection2 True
12631     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12632     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12633     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12634     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
12635     Remember "4", feature
End Sub

Private Sub Build107()
    Dim feature As Object
    Dim transform As Variant
12641     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12644     doc.ClearSelection2 True
12645     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12646     Set feature = InsertComponent("P01a", "block", transform, True)
12647     Remember "0", feature
12648     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [5, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12651     doc.ClearSelection2 True
12652     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.005#, 0.0#, 0.01#, 1, 0, 0, 0)
12653     Set feature = InsertComponent("P01a", "block2", transform, False)
12654     Remember "1", feature
12655     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12658     doc.ClearSelection2 True
12659     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12661     doc.ClearSelection2 True
12662     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12663     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12664     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12665     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
12666     Remember "2", feature
12667     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
12668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12670     doc.ClearSelection2 True
12671     callInputs = "mate block2-rigid-2 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12673     doc.ClearSelection2 True
12674     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12675     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12676     Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower", 5, 0, False, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12677     If feature Is Nothing Then
12678         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12680         doc.ClearSelection2 True
12681         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12682         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12683         Set feature = TryMate("block2-rigid-2", 1, "limits 0", 5, 0, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12684         If Not feature Is Nothing Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
12686     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
12687     If PoseError("block2") > 0.00001 Then
12688         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
12690         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
12692         doc.ClearSelection2 True
12693         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12694         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12695         Set feature = TryMate("block2-rigid-2", 0, "Dist=Upper=Lower, flip", 5, 0, True, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12696         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
12698             doc.ClearSelection2 True
12699             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12700             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
12701             Set feature = TryMate("block2-rigid-2", 1, "limits 0, flip", 5, 0, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
12703         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-rigid-2"
12704         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
12706     Remember "3", feature
12707     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12710     doc.ClearSelection2 True
12711     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12713     doc.ClearSelection2 True
12714     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12715     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
12716     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12717     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
12718     Remember "4", feature
End Sub

Private Sub Build108()
    Dim feature As Object
    Dim transform As Variant
12724     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12727     doc.ClearSelection2 True
12728     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12729     Set feature = InsertComponent("P01a", "block", transform, True)
12730     Remember "0", feature
12731     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 180}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12734     doc.ClearSelection2 True
12735     transform = Array(-1.0#, 0.0#, 0.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12736     Set feature = InsertComponent("P01a", "block2", transform, False)
12737     Remember "1", feature
12738     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12741     doc.ClearSelection2 True
12742     callInputs = "mate block2-rigid-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12744     doc.ClearSelection2 True
12745     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12746     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12747     Set feature = TryMate("block2-rigid-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12748     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-1 (see the option lines of the log)"
12749     Remember "2", feature
12750     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12753     doc.ClearSelection2 True
12754     callInputs = "mate block2-rigid-2 coincident a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [-10.0, 0.0, 5.0], ""normal"": ""-X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12756     doc.ClearSelection2 True
12757     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
12758     Pick ComponentGeom("block2", "face", -0.01#, 0.0#, 0.005#, -1, 0, 0), True, 1
12759     Set feature = TryMate("block2-rigid-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12760     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-2 (see the option lines of the log)"
12761     Remember "3", feature
12762     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}, ""joint"": ""rigid"", ""moving"": ""block2"", ""name"": ""block2-rigid-3"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12765     doc.ClearSelection2 True
12766     callInputs = "mate block2-rigid-3 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, -15.0, 5.0], ""normal"": ""-Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12768     doc.ClearSelection2 True
12769     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
12770     Pick ComponentGeom("block2", "face", 0.0#, -0.015#, 0.005#, 0, -1, 0), True, 1
12771     Set feature = TryMate("block2-rigid-3", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12772     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-rigid-3 (see the option lines of the log)"
12773     Remember "4", feature
End Sub

Private Sub Build109()
    Dim feature As Object
    Dim transform As Variant
12779     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12782     doc.ClearSelection2 True
12783     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12784     Set feature = InsertComponent("P02a", "ring", transform, True)
12785     Remember "0", feature
12786     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12789     doc.ClearSelection2 True
12790     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12791     Set feature = InsertComponent("P01a", "block", transform, False)
12792     Remember "1", feature
12793     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12796     doc.ClearSelection2 True
12797     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12799     doc.ClearSelection2 True
12800     PickReference "block", "Origin", False
12801     PickReference "ring", "Origin", True
12802     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12803     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12804     Remember "2", feature
12805     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12808     doc.ClearSelection2 True
12809     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12811     doc.ClearSelection2 True
12812     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12813     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12814     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12815     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12816     Remember "3", feature
12817     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
12818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12820     doc.ClearSelection2 True
12821     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12823     doc.ClearSelection2 True
12824     PickReference "block", "Right", False
12825     PickReference "ring", "Right", True
12826     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
12827     If feature Is Nothing Then
12828         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12830         doc.ClearSelection2 True
12831         PickReference "block", "Right", False
12832         PickReference "ring", "Right", True
12833         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12834         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12836     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12837     Remember "4", feature
End Sub

Private Sub Build110()
    Dim feature As Object
    Dim transform As Variant
12843     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12846     doc.ClearSelection2 True
12847     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12848     Set feature = InsertComponent("P02a", "ring", transform, True)
12849     Remember "0", feature
12850     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12853     doc.ClearSelection2 True
12854     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12855     Set feature = InsertComponent("P01a", "block", transform, False)
12856     Remember "1", feature
12857     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12860     doc.ClearSelection2 True
12861     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12863     doc.ClearSelection2 True
12864     PickReference "block", "Origin", False
12865     PickReference "ring", "Origin", True
12866     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12867     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12868     Remember "2", feature
12869     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12872     doc.ClearSelection2 True
12873     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12875     doc.ClearSelection2 True
12876     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12877     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12878     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12879     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12880     Remember "3", feature
12881     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 90, ""min"": -45, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
12882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12884     doc.ClearSelection2 True
12885     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12887     doc.ClearSelection2 True
12888     PickReference "block", "Right", False
12889     PickReference "ring", "Right", True
12890     Set feature = TryMate("block-revolute-3", 0, "limits -0.785398..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -0.7853981633974483#, False, False, 0)
12891     If feature Is Nothing Then
12892         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12894         doc.ClearSelection2 True
12895         PickReference "block", "Right", False
12896         PickReference "ring", "Right", True
12897         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
12898         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12900     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12901     Remember "4", feature
End Sub

Private Sub Build111()
    Dim feature As Object
    Dim transform As Variant
12907     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12910     doc.ClearSelection2 True
12911     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12912     Set feature = InsertComponent("P02a", "ring", transform, True)
12913     Remember "0", feature
12914     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12917     doc.ClearSelection2 True
12918     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12919     Set feature = InsertComponent("P01a", "block", transform, False)
12920     Remember "1", feature
12921     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""origin"": true}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12924     doc.ClearSelection2 True
12925     callInputs = "mate block-revolute-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
12927     doc.ClearSelection2 True
12928     PickReference "block", "Origin", False
12929     PickReference "ring", "Origin", True
12930     Set feature = TryMate("block-revolute-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12931     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-1 (see the option lines of the log)"
12932     Remember "2", feature
12933     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""revolute"", ""moving"": ""block"", ""name"": ""block-revolute-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12936     doc.ClearSelection2 True
12937     callInputs = "mate block-revolute-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12939     doc.ClearSelection2 True
12940     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12941     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
12942     Set feature = TryMate("block-revolute-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12943     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-2 (see the option lines of the log)"
12944     Remember "3", feature
12945     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""revolute"", ""max"": 180, ""min"": 0, ""moving"": ""block"", ""name"": ""block-revolute-3"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
12946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12948     doc.ClearSelection2 True
12949     callInputs = "mate block-revolute-3 limit_angle a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
12951     doc.ClearSelection2 True
12952     PickReference "block", "Right", False
12953     PickReference "ring", "Right", True
12954     Set feature = TryMate("block-revolute-3", 0, "limits 0..3.14159", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 3.141592653589793#, 0.0#, False, False, 0)
12955     If feature Is Nothing Then
12956         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
12958         doc.ClearSelection2 True
12959         PickReference "block", "Right", False
12960         PickReference "ring", "Right", True
12961         Set feature = TryMate("block-revolute-3", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
12962         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
12964     Require feature, "SolidWorks AddMate5 refused every plan of mate block-revolute-3 (see the option lines of the log)"
12965     Remember "4", feature
End Sub

Private Sub Build112()
    Dim feature As Object
    Dim transform As Variant
12971     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12974     doc.ClearSelection2 True
12975     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
12976     Set feature = InsertComponent("P01a", "block", transform, True)
12977     Remember "0", feature
12978     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
12979     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12981     doc.ClearSelection2 True
12982     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
12983     Set feature = InsertComponent("P01a", "block2", transform, False)
12984     Remember "1", feature
12985     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
12988     doc.ClearSelection2 True
12989     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
12991     doc.ClearSelection2 True
12992     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
12993     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
12994     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
12995     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
12996     Remember "2", feature
12997     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
12998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13000     doc.ClearSelection2 True
13001     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13003     doc.ClearSelection2 True
13004     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
13005     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
13006     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13007     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
13008     Remember "3", feature
13009     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
13010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13012     doc.ClearSelection2 True
13013     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13015     doc.ClearSelection2 True
13016     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13017     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13018     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13019     If feature Is Nothing Then
13020         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13022         doc.ClearSelection2 True
13023         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13024         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13025         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13026         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13028     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
13029     If PoseError("block2") > 0.00001 Then
13030         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13032         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13034         doc.ClearSelection2 True
13035         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13036         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13037         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13038         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13040             doc.ClearSelection2 True
13041             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13042             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13043             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13045         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
13046         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13048     Remember "4", feature
End Sub

Private Sub Build113()
    Dim feature As Object
    Dim transform As Variant
13054     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13055     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13057     doc.ClearSelection2 True
13058     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13059     Set feature = InsertComponent("P01a", "block", transform, True)
13060     Remember "0", feature
13061     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13064     doc.ClearSelection2 True
13065     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.02#, 0.0#, 0.01#, 1, 0, 0, 0)
13066     Set feature = InsertComponent("P01a", "block2", transform, False)
13067     Remember "1", feature
13068     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13071     doc.ClearSelection2 True
13072     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13074     doc.ClearSelection2 True
13075     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13076     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13077     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13078     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
13079     Remember "2", feature
13080     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13083     doc.ClearSelection2 True
13084     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13086     doc.ClearSelection2 True
13087     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
13088     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
13089     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13090     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
13091     Remember "3", feature
13092     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
13093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13095     doc.ClearSelection2 True
13096     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13098     doc.ClearSelection2 True
13099     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13100     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13101     Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13102     If feature Is Nothing Then
13103         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13105         doc.ClearSelection2 True
13106         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13107         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13108         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13109         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13111     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
13112     If PoseError("block2") > 0.00001 Then
13113         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13115         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13117         doc.ClearSelection2 True
13118         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13119         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13120         Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02, flip", 5, 0, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13121         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13123             doc.ClearSelection2 True
13124             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13125             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13126             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13128         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
13129         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13131     Remember "4", feature
End Sub

Private Sub Build114()
    Dim feature As Object
    Dim transform As Variant
13137     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13138     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13140     doc.ClearSelection2 True
13141     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13142     Set feature = InsertComponent("P01a", "block", transform, True)
13143     Remember "0", feature
13144     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13147     doc.ClearSelection2 True
13148     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.01#, 1, 0, 0, 0)
13149     Set feature = InsertComponent("P01a", "block2", transform, False)
13150     Remember "1", feature
13151     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13154     doc.ClearSelection2 True
13155     callInputs = "mate block2-slider-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13157     doc.ClearSelection2 True
13158     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13159     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13160     Set feature = TryMate("block2-slider-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13161     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-1 (see the option lines of the log)"
13162     Remember "2", feature
13163     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}, ""joint"": ""slider"", ""moving"": ""block2"", ""name"": ""block2-slider-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13166     doc.ClearSelection2 True
13167     callInputs = "mate block2-slider-2 coincident a={""component"": ""block"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}} b={""component"": ""block2"", ""face"": {""contains"": [0.0, 15.0, 5.0], ""normal"": ""+Y""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13169     doc.ClearSelection2 True
13170     Pick ComponentGeom("block", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), False, 1
13171     Pick ComponentGeom("block2", "face", 0.0#, 0.015#, 0.005#, 0, 1, 0), True, 1
13172     Set feature = TryMate("block2-slider-2", 0, "coincident", 0, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13173     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-2 (see the option lines of the log)"
13174     Remember "3", feature
13175     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""align"": ""aligned"", ""b"": {""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}, ""joint"": ""slider"", ""max"": 40, ""min"": 0, ""moving"": ""block2"", ""name"": ""block2-slider-3"", ""type"": ""distance"", ""value"": 40}, ""kind"": ""assembly""}"
13176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13178     doc.ClearSelection2 True
13179     callInputs = "mate block2-slider-3 distance a={""component"": ""block"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}} b={""component"": ""block2"", ""face"": {""contains"": [10.0, 0.0, 5.0], ""normal"": ""+X""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13181     doc.ClearSelection2 True
13182     Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13183     Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13184     Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04", 5, 0, False, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13185     If feature Is Nothing Then
13186         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13188         doc.ClearSelection2 True
13189         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13190         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13191         Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored", 5, 0, False, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13192         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13194     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-slider-3 (see the option lines of the log)"
13195     If PoseError("block2") > 0.00001 Then
13196         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13198         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13200         doc.ClearSelection2 True
13201         Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13202         Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13203         Set feature = TryMate("block2-slider-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.04#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13204         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13206             doc.ClearSelection2 True
13207             Pick ComponentGeom("block", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), False, 1
13208             Pick ComponentGeom("block2", "face", 0.01#, 0.0#, 0.005#, 1, 0, 0), True, 1
13209             Set feature = TryMate("block2-slider-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.04#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13211         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-slider-3"
13212         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13214     Remember "4", feature
End Sub

Private Sub Build115()
    Dim feature As Object
    Dim transform As Variant
13220     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13223     doc.ClearSelection2 True
13224     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13225     Set feature = InsertComponent("P02a", "ring", transform, True)
13226     Remember "0", feature
13227     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13230     doc.ClearSelection2 True
13231     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13232     Set feature = InsertComponent("P01a", "block", transform, False)
13233     Remember "1", feature
13234     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13237     doc.ClearSelection2 True
13238     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13240     doc.ClearSelection2 True
13241     PickReference "block", "Origin", False
13242     PickReference "ring", "Right", True
13243     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13244     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
13245     Remember "2", feature
13246     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13249     doc.ClearSelection2 True
13250     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13252     doc.ClearSelection2 True
13253     PickReference "block", "Origin", False
13254     PickReference "ring", "Top", True
13255     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13256     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
13257     Remember "3", feature
13258     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
13259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13261     doc.ClearSelection2 True
13262     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13264     doc.ClearSelection2 True
13265     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13266     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13267     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13268     If feature Is Nothing Then
13269         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13271         doc.ClearSelection2 True
13272         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13273         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13274         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13275         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13277     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
13278     If PoseError("block") > 0.00001 Then
13279         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13281         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13283         doc.ClearSelection2 True
13284         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13285         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13286         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.0#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13287         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13289             doc.ClearSelection2 True
13290             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13291             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13292             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13294         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
13295         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13297     Remember "4", feature
End Sub

Private Sub Build116()
    Dim feature As Object
    Dim transform As Variant
13303     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13306     doc.ClearSelection2 True
13307     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13308     Set feature = InsertComponent("P02a", "ring", transform, True)
13309     Remember "0", feature
13310     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 35], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13313     doc.ClearSelection2 True
13314     transform = Array(0.707106781187#, 0.707106781187#, 0.0#, -0.707106781187#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.035#, 1, 0, 0, 0)
13315     Set feature = InsertComponent("P01a", "block", transform, False)
13316     Remember "1", feature
13317     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Right""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13320     doc.ClearSelection2 True
13321     callInputs = "mate block-cylindrical-1 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13323     doc.ClearSelection2 True
13324     PickReference "block", "Origin", False
13325     PickReference "ring", "Right", True
13326     Set feature = TryMate("block-cylindrical-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13327     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-1 (see the option lines of the log)"
13328     Remember "2", feature
13329     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""origin"": true}, ""align"": ""closest"", ""b"": {""component"": ""ring"", ""plane"": ""Top""}, ""joint"": ""cylindrical"", ""moving"": ""block"", ""name"": ""block-cylindrical-2"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13332     doc.ClearSelection2 True
13333     callInputs = "mate block-cylindrical-2 coincident a={""component"": ""block"", ""origin"": true} b={""component"": ""ring"", ""plane"": ""Top""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13335     doc.ClearSelection2 True
13336     PickReference "block", "Origin", False
13337     PickReference "ring", "Top", True
13338     Set feature = TryMate("block-cylindrical-2", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13339     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-2 (see the option lines of the log)"
13340     Remember "3", feature
13341     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""aligned"", ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""joint"": ""cylindrical"", ""max"": 40, ""min"": 0, ""moving"": ""block"", ""name"": ""block-cylindrical-3"", ""type"": ""distance"", ""value"": 35}, ""kind"": ""assembly""}"
13342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13344     doc.ClearSelection2 True
13345     callInputs = "mate block-cylindrical-3 distance a={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13347     doc.ClearSelection2 True
13348     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13349     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13350     Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04", 5, 0, False, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13351     If feature Is Nothing Then
13352         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13354         doc.ClearSelection2 True
13355         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13356         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13357         Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored", 5, 0, False, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13358         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13360     Require feature, "SolidWorks AddMate5 refused every plan of mate block-cylindrical-3 (see the option lines of the log)"
13361     If PoseError("block") > 0.00001 Then
13362         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13364         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13366         doc.ClearSelection2 True
13367         Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13368         Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13369         Set feature = TryMate("block-cylindrical-3", 0, "limits 0..0.04, flip", 5, 0, True, 0.035#, 0.04#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13370         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13372             doc.ClearSelection2 True
13373             Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13374             Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), True, 1
13375             Set feature = TryMate("block-cylindrical-3", 1, "plain, limits not stored, flip", 5, 0, True, 0.035#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13377         Require feature, "SolidWorks AddMate5 refused the flipped mate block-cylindrical-3"
13378         If PoseError("block") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13380     Remember "4", feature
End Sub

Private Sub Build117()
    Dim feature As Object
    Dim transform As Variant
13386     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13389     doc.ClearSelection2 True
13390     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13391     Set feature = InsertComponent("P01a", "block", transform, True)
13392     Remember "0", feature
13393     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13396     doc.ClearSelection2 True
13397     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13398     Set feature = InsertComponent("P01a", "block2", transform, False)
13399     Remember "1", feature
13400     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13403     doc.ClearSelection2 True
13404     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13406     doc.ClearSelection2 True
13407     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13408     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13409     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13410     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
13411     Remember "2", feature
13412     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
13413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13415     doc.ClearSelection2 True
13416     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13418     doc.ClearSelection2 True
13419     PickReference "block", "Right", False
13420     PickReference "block2", "Origin", True
13421     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13422     If feature Is Nothing Then
13423         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13425         doc.ClearSelection2 True
13426         PickReference "block", "Right", False
13427         PickReference "block2", "Origin", True
13428         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13429         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13431     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
13432     If PoseError("block2") > 0.00001 Then
13433         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13435         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13437         doc.ClearSelection2 True
13438         PickReference "block", "Right", False
13439         PickReference "block2", "Origin", True
13440         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13441         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13443             doc.ClearSelection2 True
13444             PickReference "block", "Right", False
13445             PickReference "block2", "Origin", True
13446             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13448         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
13449         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13451     Remember "3", feature
13452     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 0}, ""kind"": ""assembly""}"
13453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13455     doc.ClearSelection2 True
13456     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13458     doc.ClearSelection2 True
13459     PickReference "block", "Top", False
13460     PickReference "block2", "Origin", True
13461     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13462     If feature Is Nothing Then
13463         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13465         doc.ClearSelection2 True
13466         PickReference "block", "Top", False
13467         PickReference "block2", "Origin", True
13468         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13469         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13471     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
13472     If PoseError("block2") > 0.00001 Then
13473         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13475         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13477         doc.ClearSelection2 True
13478         PickReference "block", "Top", False
13479         PickReference "block2", "Origin", True
13480         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.0#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13481         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13483             doc.ClearSelection2 True
13484             PickReference "block", "Top", False
13485             PickReference "block2", "Origin", True
13486             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13488         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
13489         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13491     Remember "4", feature
13492     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 0}, ""kind"": ""assembly""}"
13493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13495     doc.ClearSelection2 True
13496     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13498     doc.ClearSelection2 True
13499     PickReference "block2", "Right", False
13500     PickReference "block", "Right", True
13501     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
13502     If feature Is Nothing Then
13503         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13505         doc.ClearSelection2 True
13506         PickReference "block2", "Right", False
13507         PickReference "block", "Right", True
13508         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13509         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13511     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
13512     Remember "5", feature
End Sub

Private Sub Build118()
    Dim feature As Object
    Dim transform As Variant
13518     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13521     doc.ClearSelection2 True
13522     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13523     Set feature = InsertComponent("P01a", "block", transform, True)
13524     Remember "0", feature
13525     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [15, 5, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13528     doc.ClearSelection2 True
13529     transform = Array(0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1.0#, 0.015#, 0.005#, 0.01#, 1, 0, 0, 0)
13530     Set feature = InsertComponent("P01a", "block2", transform, False)
13531     Remember "1", feature
13532     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13535     doc.ClearSelection2 True
13536     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13538     doc.ClearSelection2 True
13539     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13540     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13541     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13542     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
13543     Remember "2", feature
13544     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 15}, ""kind"": ""assembly""}"
13545     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13547     doc.ClearSelection2 True
13548     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13550     doc.ClearSelection2 True
13551     PickReference "block", "Right", False
13552     PickReference "block2", "Origin", True
13553     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13554     If feature Is Nothing Then
13555         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13557         doc.ClearSelection2 True
13558         PickReference "block", "Right", False
13559         PickReference "block2", "Origin", True
13560         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13561         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13563     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
13564     If PoseError("block2") > 0.00001 Then
13565         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13567         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13569         doc.ClearSelection2 True
13570         PickReference "block", "Right", False
13571         PickReference "block2", "Origin", True
13572         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.015#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13573         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13575             doc.ClearSelection2 True
13576             PickReference "block", "Right", False
13577             PickReference "block2", "Origin", True
13578             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.015#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13580         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
13581         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13583     Remember "3", feature
13584     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": 5}, ""kind"": ""assembly""}"
13585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13587     doc.ClearSelection2 True
13588     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13590     doc.ClearSelection2 True
13591     PickReference "block", "Top", False
13592     PickReference "block2", "Origin", True
13593     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13594     If feature Is Nothing Then
13595         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13597         doc.ClearSelection2 True
13598         PickReference "block", "Top", False
13599         PickReference "block2", "Origin", True
13600         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13601         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13603     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
13604     If PoseError("block2") > 0.00001 Then
13605         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13607         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13609         doc.ClearSelection2 True
13610         PickReference "block", "Top", False
13611         PickReference "block2", "Origin", True
13612         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.005#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13613         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13615             doc.ClearSelection2 True
13616             PickReference "block", "Top", False
13617             PickReference "block2", "Origin", True
13618             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, 0.005#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13620         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
13621         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13623     Remember "4", feature
13624     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 30}, ""kind"": ""assembly""}"
13625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13627     doc.ClearSelection2 True
13628     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13630     doc.ClearSelection2 True
13631     PickReference "block2", "Right", False
13632     PickReference "block", "Right", True
13633     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
13634     If feature Is Nothing Then
13635         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13637         doc.ClearSelection2 True
13638         PickReference "block2", "Right", False
13639         PickReference "block", "Right", True
13640         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
13641         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13643     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
13644     Remember "5", feature
End Sub

Private Sub Build119()
    Dim feature As Object
    Dim transform As Variant
13650     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13653     doc.ClearSelection2 True
13654     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13655     Set feature = InsertComponent("P01a", "block", transform, True)
13656     Remember "0", feature
13657     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [20, -20, 10], ""grounded"": false, ""name"": ""block2"", ""recipe"": ""P01a"", ""turn"": [{""axis"": ""Z"", ""deg"": 90}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13660     doc.ClearSelection2 True
13661     transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.02#, -0.02#, 0.01#, 1, 0, 0, 0)
13662     Set feature = InsertComponent("P01a", "block2", transform, False)
13663     Remember "1", feature
13664     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""align"": ""anti"", ""b"": {""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}, ""joint"": ""planar"", ""moving"": ""block2"", ""name"": ""block2-planar-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13667     doc.ClearSelection2 True
13668     callInputs = "mate block2-planar-1 coincident a={""component"": ""block2"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0.0, 0.0, 10.0], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
13670     doc.ClearSelection2 True
13671     Pick ComponentGeom("block2", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
13672     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
13673     Set feature = TryMate("block2-planar-1", 0, "coincident", 0, 1, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13674     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-1 (see the option lines of the log)"
13675     Remember "2", feature
13676     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Right""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-2"", ""type"": ""distance"", ""value"": 20}, ""kind"": ""assembly""}"
13677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13679     doc.ClearSelection2 True
13680     callInputs = "mate block2-planar-2 distance a={""component"": ""block"", ""plane"": ""Right""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13682     doc.ClearSelection2 True
13683     PickReference "block", "Right", False
13684     PickReference "block2", "Origin", True
13685     Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02", 5, 2, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13686     If feature Is Nothing Then
13687         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13689         doc.ClearSelection2 True
13690         PickReference "block", "Right", False
13691         PickReference "block2", "Origin", True
13692         Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored", 5, 2, False, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13693         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13695     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-2 (see the option lines of the log)"
13696     If PoseError("block2") > 0.00001 Then
13697         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13699         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13701         doc.ClearSelection2 True
13702         PickReference "block", "Right", False
13703         PickReference "block2", "Origin", True
13704         Set feature = TryMate("block2-planar-2", 0, "limits -0.02..0.02, flip", 5, 2, True, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13705         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13707             doc.ClearSelection2 True
13708             PickReference "block", "Right", False
13709             PickReference "block2", "Origin", True
13710             Set feature = TryMate("block2-planar-2", 1, "plain, limits not stored, flip", 5, 2, True, 0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13712         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-2"
13713         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13715     Remember "3", feature
13716     apiInputs = "op=4 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""plane"": ""Top""}, ""align"": ""closest"", ""b"": {""component"": ""block2"", ""origin"": true}, ""joint"": ""planar"", ""max"": 20, ""min"": -20, ""moving"": ""block2"", ""name"": ""block2-planar-3"", ""type"": ""distance"", ""value"": -20}, ""kind"": ""assembly""}"
13717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13719     doc.ClearSelection2 True
13720     callInputs = "mate block2-planar-3 distance a={""component"": ""block"", ""plane"": ""Top""} b={""component"": ""block2"", ""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13722     doc.ClearSelection2 True
13723     PickReference "block", "Top", False
13724     PickReference "block2", "Origin", True
13725     Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02", 5, 2, False, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13726     If feature Is Nothing Then
13727         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13729         doc.ClearSelection2 True
13730         PickReference "block", "Top", False
13731         PickReference "block2", "Origin", True
13732         Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored", 5, 2, False, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13733         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13735     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-3 (see the option lines of the log)"
13736     If PoseError("block2") > 0.00001 Then
13737         RecordMitigation "mate-flip-retry", True, True
    stepLabel = currentIdentity & ": EditUndo2"
13739         doc.EditUndo2 1
    stepLabel = currentIdentity & ": ClearSelection2"
13741         doc.ClearSelection2 True
13742         PickReference "block", "Top", False
13743         PickReference "block2", "Origin", True
13744         Set feature = TryMate("block2-planar-3", 0, "limits -0.02..0.02, flip", 5, 2, True, -0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13745         If feature Is Nothing Then
    stepLabel = currentIdentity & ": ClearSelection2"
13747             doc.ClearSelection2 True
13748             PickReference "block", "Top", False
13749             PickReference "block2", "Origin", True
13750             Set feature = TryMate("block2-planar-3", 1, "plain, limits not stored, flip", 5, 2, True, -0.02#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
        End If
13752         Require feature, "SolidWorks AddMate5 refused the flipped mate block2-planar-3"
13753         If PoseError("block2") <= 0.00001 Then fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1
    End If
13755     Remember "4", feature
13756     apiInputs = "op=5 inputs(mm)={""constraint"": {""a"": {""component"": ""block2"", ""plane"": ""Right""}, ""b"": {""component"": ""block"", ""plane"": ""Right""}, ""joint"": ""planar"", ""max"": 90, ""min"": -90, ""moving"": ""block2"", ""name"": ""block2-planar-4"", ""type"": ""limit_angle"", ""value"": 90}, ""kind"": ""assembly""}"
13757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13759     doc.ClearSelection2 True
13760     callInputs = "mate block2-planar-4 limit_angle a={""component"": ""block2"", ""plane"": ""Right""} b={""component"": ""block"", ""plane"": ""Right""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13762     doc.ClearSelection2 True
13763     PickReference "block2", "Right", False
13764     PickReference "block", "Right", True
13765     Set feature = TryMate("block2-planar-4", 0, "limits -1.5708..1.5708", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, -1.5707963267948966#, False, False, 0)
13766     If feature Is Nothing Then
13767         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13769         doc.ClearSelection2 True
13770         PickReference "block2", "Right", False
13771         PickReference "block", "Right", True
13772         Set feature = TryMate("block2-planar-4", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 1.5707963267948966#, 1.5707963267948966#, 1.5707963267948966#, False, False, 0)
13773         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13775     Require feature, "SolidWorks AddMate5 refused every plan of mate block2-planar-4 (see the option lines of the log)"
13776     Remember "5", feature
End Sub

Private Sub Build120()
    Dim feature As Object
    Dim transform As Variant
13782     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13785     doc.ClearSelection2 True
13786     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
13787     Set feature = InsertComponent("P01a", "block", transform, True)
13788     Remember "0", feature
13789     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13792     doc.ClearSelection2 True
13793     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13794     Set feature = InsertComponent("P16a", "pin", transform, False)
13795     Remember "1", feature
13796     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13799     doc.ClearSelection2 True
13800     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13802     doc.ClearSelection2 True
13803     PickReference "pin", "Origin", False
13804     PickReference "", "Origin", True
13805     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13806     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13807     Remember "2", feature
End Sub

Private Sub Build121()
    Dim feature As Object
    Dim transform As Variant
13813     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13816     doc.ClearSelection2 True
13817     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
13818     Set feature = InsertComponent("P01a", "block", transform, True)
13819     Remember "0", feature
13820     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""X"", ""deg"": 30}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13823     doc.ClearSelection2 True
13824     transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 0.866025403784#, 0.5#, 0.0#, -0.5#, 0.866025403784#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13825     Set feature = InsertComponent("P16a", "pin", transform, False)
13826     Remember "1", feature
13827     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13830     doc.ClearSelection2 True
13831     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13833     doc.ClearSelection2 True
13834     PickReference "pin", "Origin", False
13835     PickReference "", "Origin", True
13836     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13837     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13838     Remember "2", feature
End Sub

Private Sub Build122()
    Dim feature As Object
    Dim transform As Variant
13844     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, -10], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13847     doc.ClearSelection2 True
13848     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, -0.01#, 1, 0, 0, 0)
13849     Set feature = InsertComponent("P01a", "block", transform, True)
13850     Remember "0", feature
13851     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a"", ""turn"": [{""axis"": ""Y"", ""deg"": 45}]}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13854     doc.ClearSelection2 True
13855     transform = Array(0.707106781187#, 0.0#, -0.707106781187#, 0.0#, 1.0#, 0.0#, 0.707106781187#, 0.0#, 0.707106781187#, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13856     Set feature = InsertComponent("P16a", "pin", transform, False)
13857     Remember "1", feature
13858     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""origin"": true}, ""align"": ""closest"", ""b"": {""origin"": true}, ""joint"": ""ball"", ""moving"": ""pin"", ""name"": ""pin-ball-1"", ""type"": ""coincident""}, ""kind"": ""assembly""}"
13859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13861     doc.ClearSelection2 True
13862     callInputs = "mate pin-ball-1 coincident a={""component"": ""pin"", ""origin"": true} b={""origin"": true}"
    stepLabel = currentIdentity & ": ClearSelection2"
13864     doc.ClearSelection2 True
13865     PickReference "pin", "Origin", False
13866     PickReference "", "Origin", True
13867     Set feature = TryMate("pin-ball-1", 0, "coincident", 0, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
13868     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-1 (see the option lines of the log)"
13869     Remember "2", feature
13870     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""plane"": ""Front""}, ""b"": {""plane"": ""Front""}, ""joint"": ""ball"", ""max"": 45, ""min"": 0, ""moving"": ""pin"", ""name"": ""pin-ball-2"", ""type"": ""limit_angle"", ""value"": 45}, ""kind"": ""assembly""}"
13871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13873     doc.ClearSelection2 True
13874     callInputs = "mate pin-ball-2 limit_angle a={""component"": ""pin"", ""plane"": ""Front""} b={""plane"": ""Front""}"
    stepLabel = currentIdentity & ": ClearSelection2"
13876     doc.ClearSelection2 True
13877     PickReference "pin", "Front", False
13878     PickReference "", "Front", True
13879     Set feature = TryMate("pin-ball-2", 0, "limits 0..0.785398", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.0#, False, False, 0)
13880     If feature Is Nothing Then
13881         RecordMitigation "limit-mate-plain", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
13883         doc.ClearSelection2 True
13884         PickReference "pin", "Front", False
13885         PickReference "", "Front", True
13886         Set feature = TryMate("pin-ball-2", 1, "plain, limits not stored", 6, 2, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
13887         If Not feature Is Nothing Then fallbackSuccesses("limit-mate-plain") = fallbackSuccesses("limit-mate-plain") + 1
    End If
13889     Require feature, "SolidWorks AddMate5 refused every plan of mate pin-ball-2 (see the option lines of the log)"
13890     Remember "3", feature
End Sub

Private Sub Build123()
    Dim feature As Object
    Dim transform As Variant
13896     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""fillet"", ""recipe"": ""P04a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13899     doc.ClearSelection2 True
13900     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13901     Set feature = InsertComponent("P04a", "fillet", transform, True)
13902     Remember "0", feature
13903     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""mirror"": {""component"": ""fillet"", ""corner"": [10.0, 15.0, 5.0], ""mode"": ""instance"", ""name"": ""fillet_m"", ""orientations"": [0, 3, 2, 1], ""plane"": {""normal"": ""X"", ""offset"": 20}}, ""type"": ""assembly""}"
13904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13906     doc.ClearSelection2 True
13907     MirrorComponent "fillet", "fillet_m", "X", 0.02#, False, "", Array(10.0#, 15.0#, 5.0#), Array(0, 3, 2, 1)
13908     Set feature = components("fillet_m")
13909     Remember "1", feature
End Sub

Private Sub Build124()
    Dim feature As Object
    Dim transform As Variant
13915     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""fillet"", ""recipe"": ""P04a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13918     doc.ClearSelection2 True
13919     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13920     Set feature = InsertComponent("P04a", "fillet", transform, True)
13921     Remember "0", feature
13922     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""mirror"": {""component"": ""fillet"", ""corner"": [10.0, 15.0, 5.0], ""mode"": ""instance"", ""name"": ""fillet_m"", ""orientations"": [3, 0, 2, 1], ""plane"": {""normal"": ""Y"", ""offset"": 40}}, ""type"": ""assembly""}"
13923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13925     doc.ClearSelection2 True
13926     MirrorComponent "fillet", "fillet_m", "Y", 0.04#, False, "", Array(10.0#, 15.0#, 5.0#), Array(3, 0, 2, 1)
13927     Set feature = components("fillet_m")
13928     Remember "1", feature
End Sub

Private Sub Build125()
    Dim feature As Object
    Dim transform As Variant
13934     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""fillet"", ""recipe"": ""P04a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13937     doc.ClearSelection2 True
13938     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13939     Set feature = InsertComponent("P04a", "fillet", transform, True)
13940     Remember "0", feature
13941     apiInputs = "op=1 inputs(mm)={""kind"": ""assembly"", ""mirror"": {""component"": ""fillet"", ""corner"": [10.0, 15.0, 5.0], ""mode"": ""new_part"", ""name"": ""fillet_m"", ""orientations"": [0, 3, 2, 1], ""part"": ""P04a-mirrored"", ""plane"": {""normal"": ""X"", ""offset"": 20}}, ""type"": ""assembly""}"
13942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13944     doc.ClearSelection2 True
13945     MirrorComponent "fillet", "fillet_m", "X", 0.02#, True, "P04a-mirrored", Array(10.0#, 15.0#, 5.0#), Array(0, 3, 2, 1)
13946     Set feature = components("fillet_m")
13947     Remember "1", feature
End Sub

Private Sub Build126()
    Dim feature As Object
    Dim transform As Variant
13953     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A21-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
13954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13956     doc.ClearSelection2 True
13957     BeginSubassembly "A21-pair"
13958     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13961     doc.ClearSelection2 True
13962     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13963     Set feature = InsertComponent("P01a", "block", transform, False)
13964     Remember "0", feature
13965     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13968     doc.ClearSelection2 True
13969     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
13970     Set feature = InsertComponent("P16a", "pin", transform, False)
13971     Remember "1", feature
13972     EndSubassembly "A21-pair"
13973     Set feature = doc
13974     Remember "0", feature
13975     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A21-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13978     doc.ClearSelection2 True
13979     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
13980     Set feature = InsertSubassembly("A21-pair", "pair", transform, True)
13981     Remember "1", feature
13982     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""pair"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 40}}, ""type"": ""assembly""}"
13983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13985     doc.ClearSelection2 True
13986     Set feature = ComponentPattern("pair", False, Array(1, 0, 0), 3, 0.04#, Array(0, 1, 0), 1, 0.0#)
13987     Remember "2", feature
End Sub

Private Sub Build127()
    Dim feature As Object
    Dim transform As Variant
13993     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A21-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
13994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
13996     doc.ClearSelection2 True
13997     BeginSubassembly "A21-pair"
13998     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
13999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14001     doc.ClearSelection2 True
14002     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14003     Set feature = InsertComponent("P01a", "block", transform, False)
14004     Remember "0", feature
14005     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14008     doc.ClearSelection2 True
14009     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14010     Set feature = InsertComponent("P16a", "pin", transform, False)
14011     Remember "1", feature
14012     EndSubassembly "A21-pair"
14013     Set feature = doc
14014     Remember "0", feature
14015     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A21-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14018     doc.ClearSelection2 True
14019     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14020     Set feature = InsertSubassembly("A21-pair", "pair", transform, True)
14021     Remember "1", feature
14022     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""pair"", ""dir1"": {""axis"": ""X"", ""count"": 2, ""spacing"": 25}}, ""type"": ""assembly""}"
14023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14025     doc.ClearSelection2 True
14026     Set feature = ComponentPattern("pair", False, Array(1, 0, 0), 2, 0.025#, Array(0, 1, 0), 1, 0.0#)
14027     Remember "2", feature
End Sub

Private Sub Build128()
    Dim feature As Object
    Dim transform As Variant
14033     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A21-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
14034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14036     doc.ClearSelection2 True
14037     BeginSubassembly "A21-pair"
14038     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14039     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14041     doc.ClearSelection2 True
14042     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14043     Set feature = InsertComponent("P01a", "block", transform, False)
14044     Remember "0", feature
14045     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14048     doc.ClearSelection2 True
14049     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14050     Set feature = InsertComponent("P16a", "pin", transform, False)
14051     Remember "1", feature
14052     EndSubassembly "A21-pair"
14053     Set feature = doc
14054     Remember "0", feature
14055     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A21-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14058     doc.ClearSelection2 True
14059     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14060     Set feature = InsertSubassembly("A21-pair", "pair", transform, True)
14061     Remember "1", feature
14062     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""pair"", ""dir1"": {""axis"": ""Y"", ""count"": 3, ""spacing"": 40}}, ""type"": ""assembly""}"
14063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14065     doc.ClearSelection2 True
14066     Set feature = ComponentPattern("pair", False, Array(0, 1, 0), 3, 0.04#, Array(0, 1, 0), 1, 0.0#)
14067     Remember "2", feature
End Sub

Private Sub Build129()
    Dim feature As Object
    Dim transform As Variant
14073     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A21-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
14074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14076     doc.ClearSelection2 True
14077     BeginSubassembly "A21-pair"
14078     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14081     doc.ClearSelection2 True
14082     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14083     Set feature = InsertComponent("P01a", "block", transform, False)
14084     Remember "0", feature
14085     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14088     doc.ClearSelection2 True
14089     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14090     Set feature = InsertComponent("P16a", "pin", transform, False)
14091     Remember "1", feature
14092     EndSubassembly "A21-pair"
14093     Set feature = doc
14094     Remember "0", feature
14095     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A21-pair"", ""at"": [40, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14098     doc.ClearSelection2 True
14099     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
14100     Set feature = InsertSubassembly("A21-pair", "pair", transform, True)
14101     Remember "1", feature
14102     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""circular"": {""angle"": 360, ""axis"": ""Z"", ""count"": 3, ""rotate"": true}, ""component"": ""pair""}, ""type"": ""assembly""}"
14103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14105     doc.ClearSelection2 True
14106     Set feature = ComponentPattern("pair", True, Array(0, 0, 1), 3, 6.283185307179586#, Array(0, 0, 1), 1, 0.0#)
14107     Remember "2", feature
End Sub

Private Sub Build130()
    Dim feature As Object
    Dim transform As Variant
14113     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A21-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
14114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14116     doc.ClearSelection2 True
14117     BeginSubassembly "A21-pair"
14118     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": false, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14121     doc.ClearSelection2 True
14122     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14123     Set feature = InsertComponent("P01a", "block", transform, False)
14124     Remember "0", feature
14125     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14128     doc.ClearSelection2 True
14129     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14130     Set feature = InsertComponent("P16a", "pin", transform, False)
14131     Remember "1", feature
14132     EndSubassembly "A21-pair"
14133     Set feature = doc
14134     Remember "0", feature
14135     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A21-pair"", ""at"": [40, 0, 0], ""grounded"": true, ""name"": ""pair""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14138     doc.ClearSelection2 True
14139     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
14140     Set feature = InsertSubassembly("A21-pair", "pair", transform, True)
14141     Remember "1", feature
14142     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""circular"": {""angle"": 360, ""axis"": ""Z"", ""count"": 2, ""rotate"": true}, ""component"": ""pair""}, ""type"": ""assembly""}"
14143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14145     doc.ClearSelection2 True
14146     Set feature = ComponentPattern("pair", True, Array(0, 0, 1), 2, 6.283185307179586#, Array(0, 0, 1), 1, 0.0#)
14147     Remember "2", feature
End Sub

Private Sub Build131()
    Dim feature As Object
    Dim transform As Variant
14153     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""external"": true, ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14156     doc.ClearSelection2 True
14157     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14158     Set feature = InsertComponent("P01a", "block", transform, True)
14159     NoteOption "block is placed from its own file P01a.sldprt, a linked (external) reference, not an embedded copy"
14160     Remember "0", feature
14161     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""external"": true, ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14164     doc.ClearSelection2 True
14165     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
14166     Set feature = InsertComponent("P16a", "pin", transform, False)
14167     NoteOption "pin is placed from its own file P16a.sldprt, a linked (external) reference, not an embedded copy"
14168     Remember "1", feature
End Sub

Private Sub Build132()
    Dim feature As Object
    Dim transform As Variant
14174     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""external"": true, ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14177     doc.ClearSelection2 True
14178     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14179     Set feature = InsertComponent("P01a", "block", transform, True)
14180     NoteOption "block is placed from its own file P01a.sldprt, a linked (external) reference, not an embedded copy"
14181     Remember "0", feature
14182     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""external"": true, ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14185     doc.ClearSelection2 True
14186     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
14187     Set feature = InsertComponent("P16a", "pin", transform, False)
14188     NoteOption "pin is placed from its own file P16a.sldprt, a linked (external) reference, not an embedded copy"
14189     Remember "1", feature
14190     apiInputs = "op=2 inputs(mm)={""component"": ""pin"", ""kind"": ""assembly"", ""make_virtual"": true, ""type"": ""assembly""}"
14191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14193     doc.ClearSelection2 True
14194     Set feature = MakeVirtualComponent("pin")
14195     Remember "2", feature
End Sub

Private Sub Build133()
    Dim feature As Object
    Dim transform As Variant
14201     apiInputs = "op=0 inputs(mm)={""copy_part"": {""file"": ""A23c-P01a"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14204     doc.ClearSelection2 True
14205     CopyPart "P01a", "A23c-P01a"
14206     Set feature = doc
14207     Remember "0", feature
14208     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""external"": true, ""file"": ""A23c-P01a"", ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14211     doc.ClearSelection2 True
14212     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14213     Set feature = InsertComponent("A23c-P01a", "block", transform, True)
14214     NoteOption "block is placed from its own file A23c-P01a.sldprt, a linked (external) reference, not an embedded copy"
14215     Remember "1", feature
14216     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [40, 0, 0], ""external"": true, ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14219     doc.ClearSelection2 True
14220     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.04#, 0.0#, 0.0#, 1, 0, 0, 0)
14221     Set feature = InsertComponent("P16a", "pin", transform, False)
14222     NoteOption "pin is placed from its own file P16a.sldprt, a linked (external) reference, not an embedded copy"
14223     Remember "2", feature
14224     apiInputs = "op=3 inputs(mm)={""kind"": ""assembly"", ""source_edit"": {""becomes"": ""P01b"", ""file"": ""A23c-P01a"", ""height"": 12.0, ""original"": 10.0, ""recipe"": ""P01a""}, ""type"": ""assembly"", ""update_references"": true}"
14225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14227     doc.ClearSelection2 True
14228     SourceEdit "P01a", "A23c-P01a", 10.0#, 12.0#
14229     Set feature = doc
14230     Remember "3", feature
End Sub

Private Sub Build134()
    Dim feature As Object
    Dim transform As Variant
14236     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A24-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
14237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14239     doc.ClearSelection2 True
14240     BeginSubassembly "A24-pair"
14241     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14244     doc.ClearSelection2 True
14245     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14246     Set feature = InsertComponent("P01a", "block", transform, True)
14247     Remember "0", feature
14248     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14251     doc.ClearSelection2 True
14252     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14253     Set feature = InsertComponent("P16a", "pin", transform, False)
14254     Remember "1", feature
14255     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14258     doc.ClearSelection2 True
14259     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14261     doc.ClearSelection2 True
14262     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14263     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14264     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14265     Remember "2", feature
14266     EndSubassembly "A24-pair"
14267     Set feature = doc
14268     Remember "0", feature
14269     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A24-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair1""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14272     doc.ClearSelection2 True
14273     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14274     Set feature = InsertSubassembly("A24-pair", "pair1", transform, True)
14275     Remember "1", feature
14276     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A24-pair"", ""at"": [50, 0, 0], ""grounded"": true, ""name"": ""pair2""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14279     doc.ClearSelection2 True
14280     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.05#, 0.0#, 0.0#, 1, 0, 0, 0)
14281     Set feature = InsertSubassembly("A24-pair", "pair2", transform, True)
14282     Remember "2", feature
14283     apiInputs = "op=3 inputs(mm)={""component"": ""pair2"", ""flexible"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
14284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14286     doc.ClearSelection2 True
14287     Set feature = components("pair2")
14288     SetSolving feature, True
14289     Remember "3", feature
14290     apiInputs = "op=4 inputs(mm)={""kind"": ""assembly"", ""move"": {""by"": [6, 0, 0], ""component"": ""pair2/pin""}, ""type"": ""assembly""}"
14291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14293     doc.ClearSelection2 True
14294     MoveComponent "pair2/pin", 6.0#, 0.0#, 0.0#
14295     Set feature = doc
14296     Remember "4", feature
End Sub

Private Sub Build135()
    Dim feature As Object
    Dim transform As Variant
14302     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""subassembly"": {""file"": ""A24-pair"", ""ops"": [{""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}, {""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}]}, ""type"": ""assembly""}"
14303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14305     doc.ClearSelection2 True
14306     BeginSubassembly "A24-pair"
14307     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14310     doc.ClearSelection2 True
14311     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14312     Set feature = InsertComponent("P01a", "block", transform, True)
14313     Remember "0", feature
14314     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14317     doc.ClearSelection2 True
14318     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14319     Set feature = InsertComponent("P16a", "pin", transform, False)
14320     Remember "1", feature
14321     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14324     doc.ClearSelection2 True
14325     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14327     doc.ClearSelection2 True
14328     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14329     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14330     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14331     Remember "2", feature
14332     EndSubassembly "A24-pair"
14333     Set feature = doc
14334     Remember "0", feature
14335     apiInputs = "op=1 inputs(mm)={""insert"": {""assembly"": ""A24-pair"", ""at"": [0, 0, 0], ""grounded"": true, ""name"": ""pair1""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14338     doc.ClearSelection2 True
14339     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14340     Set feature = InsertSubassembly("A24-pair", "pair1", transform, True)
14341     Remember "1", feature
14342     apiInputs = "op=2 inputs(mm)={""insert"": {""assembly"": ""A24-pair"", ""at"": [50, 0, 0], ""grounded"": true, ""name"": ""pair2""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14345     doc.ClearSelection2 True
14346     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.05#, 0.0#, 0.0#, 1, 0, 0, 0)
14347     Set feature = InsertSubassembly("A24-pair", "pair2", transform, True)
14348     Remember "2", feature
14349     apiInputs = "op=3 inputs(mm)={""component"": ""pair2"", ""flexible"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
14350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14352     doc.ClearSelection2 True
14353     Set feature = components("pair2")
14354     SetSolving feature, True
14355     Remember "3", feature
14356     apiInputs = "op=4 inputs(mm)={""kind"": ""assembly"", ""move"": {""by"": [6, 0, 0], ""component"": ""pair2/pin""}, ""type"": ""assembly""}"
14357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14359     doc.ClearSelection2 True
14360     MoveComponent "pair2/pin", 6.0#, 0.0#, 0.0#
14361     Set feature = doc
14362     Remember "4", feature
14363     apiInputs = "op=5 inputs(mm)={""component"": ""pair1"", ""flexible"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
14364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14366     doc.ClearSelection2 True
14367     Set feature = components("pair1")
14368     SetSolving feature, True
14369     Remember "5", feature
14370     apiInputs = "op=6 inputs(mm)={""kind"": ""assembly"", ""move"": {""by"": [-6, 0, 0], ""component"": ""pair1/pin""}, ""type"": ""assembly""}"
14371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14373     doc.ClearSelection2 True
14374     MoveComponent "pair1/pin", -6.0#, 0.0#, 0.0#
14375     Set feature = doc
14376     Remember "6", feature
End Sub

Private Sub Build136()
    Dim feature As Object
    Dim transform As Variant
14382     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14385     doc.ClearSelection2 True
14386     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14387     Set feature = InsertComponent("P01a", "block", transform, True)
14388     Remember "0", feature
14389     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14392     doc.ClearSelection2 True
14393     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14394     Set feature = InsertComponent("P16a", "pin", transform, False)
14395     Remember "1", feature
14396     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14399     doc.ClearSelection2 True
14400     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
14401     Set feature = InsertComponent("P02a", "ring", transform, True)
14402     Remember "2", feature
14403     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14406     doc.ClearSelection2 True
14407     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14409     doc.ClearSelection2 True
14410     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14411     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14412     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14413     Remember "3", feature
End Sub

Private Sub Build137()
    Dim feature As Object
    Dim transform As Variant
14419     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14422     doc.ClearSelection2 True
14423     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14424     Set feature = InsertComponent("P01a", "block", transform, True)
14425     Remember "0", feature
14426     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14429     doc.ClearSelection2 True
14430     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14431     Set feature = InsertComponent("P16a", "pin", transform, False)
14432     Remember "1", feature
14433     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14436     doc.ClearSelection2 True
14437     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
14438     Set feature = InsertComponent("P02a", "ring", transform, True)
14439     Remember "2", feature
14440     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14443     doc.ClearSelection2 True
14444     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14446     doc.ClearSelection2 True
14447     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14448     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14449     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14450     Remember "3", feature
14451     apiInputs = "op=4 inputs(mm)={""component"": ""pin"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
14452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14454     doc.ClearSelection2 True
14455     Set feature = components("pin")
    stepLabel = currentIdentity & ": SetSuppression2"
14457     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
14458     Remember "4", feature
End Sub

Private Sub Build138()
    Dim feature As Object
    Dim transform As Variant
14464     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14467     doc.ClearSelection2 True
14468     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14469     Set feature = InsertComponent("P01a", "block", transform, True)
14470     Remember "0", feature
14471     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14474     doc.ClearSelection2 True
14475     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14476     Set feature = InsertComponent("P16a", "pin", transform, False)
14477     Remember "1", feature
14478     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14481     doc.ClearSelection2 True
14482     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
14483     Set feature = InsertComponent("P02a", "ring", transform, True)
14484     Remember "2", feature
14485     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14488     doc.ClearSelection2 True
14489     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14491     doc.ClearSelection2 True
14492     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14493     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14494     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14495     Remember "3", feature
14496     apiInputs = "op=4 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
14497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14499     doc.ClearSelection2 True
14500     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
14502     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
14503     Remember "4", feature
End Sub

Private Sub Build139()
    Dim feature As Object
    Dim transform As Variant
14509     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14512     doc.ClearSelection2 True
14513     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14514     Set feature = InsertComponent("P01a", "block", transform, True)
14515     Remember "0", feature
14516     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14519     doc.ClearSelection2 True
14520     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14521     Set feature = InsertComponent("P16a", "pin", transform, False)
14522     Remember "1", feature
14523     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [60, 0, 0], ""grounded"": true, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14526     doc.ClearSelection2 True
14527     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)
14528     Set feature = InsertComponent("P02a", "ring", transform, True)
14529     Remember "2", feature
14530     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14531     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14533     doc.ClearSelection2 True
14534     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14536     doc.ClearSelection2 True
14537     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14538     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14539     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14540     RememberMate "pin_top"
14541     Remember "3", feature
14542     apiInputs = "op=4 inputs(mm)={""kind"": ""assembly"", ""mate"": ""pin_top"", ""suppressed"": true, ""type"": ""assembly""}"
14543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14545     doc.ClearSelection2 True
14546     SuppressMate "pin_top"
14547     Set feature = mateFeatures("pin_top")
14548     Remember "4", feature
End Sub

Private Sub Build140()
    Dim feature As Object
    Dim transform As Variant
14554     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""part_configuration"": {""active"": ""Tall"", ""file"": ""A26a-P01a"", ""height"": 12, ""like"": ""P01b"", ""name"": ""Tall"", ""original"": 10.0, ""recipe"": ""P01a""}, ""type"": ""assembly""}"
14555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14557     doc.ClearSelection2 True
14558     PartConfiguration "P01a", "A26a-P01a", "Tall", 10.0#, 12.0#, "Tall"
14559     Set feature = doc
14560     Remember "0", feature
14561     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""config"": ""Tall"", ""file"": ""A26a-P01a"", ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14564     doc.ClearSelection2 True
14565     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14566     Set feature = InsertComponent("A26a-P01a", "block", transform, True, "Tall")
14567     Remember "1", feature
14568     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [0, 0, 12], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14571     doc.ClearSelection2 True
14572     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.012#, 1, 0, 0, 0)
14573     Set feature = InsertComponent("P16a", "pin", transform, False)
14574     Remember "2", feature
14575     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 12], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14578     doc.ClearSelection2 True
14579     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 12], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14581     doc.ClearSelection2 True
14582     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14583     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.012#, 0, 0, 1), True, 1
14584     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14585     Remember "3", feature
End Sub

Private Sub Build141()
    Dim feature As Object
    Dim transform As Variant
14591     apiInputs = "op=0 inputs(mm)={""kind"": ""assembly"", ""part_configuration"": {""active"": ""Default"", ""file"": ""A26b-P01a"", ""height"": 12, ""like"": ""P01b"", ""name"": ""Tall"", ""original"": 10.0, ""recipe"": ""P01a""}, ""type"": ""assembly""}"
14592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14594     doc.ClearSelection2 True
14595     PartConfiguration "P01a", "A26b-P01a", "Tall", 10.0#, 12.0#, "Default"
14596     Set feature = doc
14597     Remember "0", feature
14598     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""config"": ""Default"", ""file"": ""A26b-P01a"", ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14601     doc.ClearSelection2 True
14602     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
14603     Set feature = InsertComponent("A26b-P01a", "block", transform, True, "Default")
14604     Remember "1", feature
14605     apiInputs = "op=2 inputs(mm)={""insert"": {""at"": [0, 0, 10], ""grounded"": false, ""name"": ""pin"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14608     doc.ClearSelection2 True
14609     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.01#, 1, 0, 0, 0)
14610     Set feature = InsertComponent("P16a", "pin", transform, False)
14611     Remember "2", feature
14612     apiInputs = "op=3 inputs(mm)={""constraint"": {""a"": {""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""name"": ""pin_top"", ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
14613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14615     doc.ClearSelection2 True
14616     callInputs = "mate mate a={""component"": ""pin"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
14618     doc.ClearSelection2 True
14619     Pick ComponentGeom("pin", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), False, 1
14620     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
14621     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
14622     Remember "3", feature
End Sub

Private Sub Build142()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
14629     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
14630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14632     doc.ClearSelection2 True
14633     StartSketch "XZ", Nothing, 0.0#
14634     p = LocalPoint(0.0#, 0.0#, 0.0#)
14635     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
14636     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14638     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
14639     EndEntity
14640     Require segment, "Sketch entity creation failed"
14641     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
14643     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14645     doc.SketchManager.InsertSketch True
14646     Set feature = NewestFeature()
14647     Remember "axis_circle", feature
14648     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
14649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14651     doc.ClearSelection2 True
14652     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
14653     Remember "curve", feature
14654     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
14655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14657     doc.ClearSelection2 True
14658     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
14659     Remember "profile_plane", feature
14660     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
14661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14663     doc.ClearSelection2 True
14664     StartSketchOnFeature Ref("profile_plane")
14665     VerifyProfilePlane
14666     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
14667     ProfileCentre p
14668     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
14669     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14671     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
14672     EndEntity
14673     Require segment, "Sketch entity creation failed"
14674     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
14675     PierceCircle segment, Ref("curve")
14676     profileCircleRadius = 0.001#
14677     DiagCircleCentre segment
14678     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
14680     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14682     doc.SketchManager.InsertSketch True
14683     Set feature = NewestFeature()
14684     Remember "profile", feature
14685     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
14686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14688     doc.ClearSelection2 True
14689     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
14690     Remember "4", feature
End Sub

Private Sub Build143()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
14697     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
14698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14700     doc.ClearSelection2 True
14701     StartSketch "XZ", Nothing, 0.0#
14702     p = LocalPoint(0.0#, 0.0#, 0.0#)
14703     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
14704     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14706     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
14707     EndEntity
14708     Require segment, "Sketch entity creation failed"
14709     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
14711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14713     doc.SketchManager.InsertSketch True
14714     Set feature = NewestFeature()
14715     Remember "axis_circle", feature
14716     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
14717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14719     doc.ClearSelection2 True
14720     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
14721     Remember "curve", feature
14722     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
14723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14725     doc.ClearSelection2 True
14726     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
14727     Remember "profile_plane", feature
14728     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
14729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14731     doc.ClearSelection2 True
14732     StartSketchOnFeature Ref("profile_plane")
14733     VerifyProfilePlane
14734     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
14735     ProfileCentre p
14736     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
14737     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14739     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
14740     EndEntity
14741     Require segment, "Sketch entity creation failed"
14742     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
14743     PierceCircle segment, Ref("curve")
14744     profileCircleRadius = 0.001#
14745     DiagCircleCentre segment
14746     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
14748     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14750     doc.SketchManager.InsertSketch True
14751     Set feature = NewestFeature()
14752     Remember "profile", feature
14753     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
14754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14756     doc.ClearSelection2 True
14757     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
14758     Remember "4", feature
End Sub

Private Sub Build144()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
14765     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
14766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14768     doc.ClearSelection2 True
14769     StartSketch "XZ", Nothing, 0.0#
14770     p = LocalPoint(0.0#, 0.0#, 0.0#)
14771     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
14772     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14774     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
14775     EndEntity
14776     Require segment, "Sketch entity creation failed"
14777     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
14779     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14781     doc.SketchManager.InsertSketch True
14782     Set feature = NewestFeature()
14783     Remember "axis_circle", feature
14784     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
14785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14787     doc.ClearSelection2 True
14788     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
14789     Remember "curve", feature
14790     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
14791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14793     doc.ClearSelection2 True
14794     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
14795     Remember "profile_plane", feature
14796     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
14797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14799     doc.ClearSelection2 True
14800     StartSketchOnFeature Ref("profile_plane")
14801     VerifyProfilePlane
14802     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
14803     ProfileCentre p
14804     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
14805     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14807     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
14808     EndEntity
14809     Require segment, "Sketch entity creation failed"
14810     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
14811     PierceCircle segment, Ref("curve")
14812     profileCircleRadius = 0.001#
14813     DiagCircleCentre segment
14814     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
14816     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14818     doc.SketchManager.InsertSketch True
14819     Set feature = NewestFeature()
14820     Remember "profile", feature
14821     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
14822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14824     doc.ClearSelection2 True
14825     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
14826     Remember "4", feature
End Sub

Private Sub Build145()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
14833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
14834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14836     doc.ClearSelection2 True
14837     StartSketch "XZ", Nothing, 0.0#
14838     p = LocalPoint(0.0#, 0.0#, 0.0#)
14839     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
14840     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14842     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
14843     EndEntity
14844     Require segment, "Sketch entity creation failed"
14845     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
14847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14849     doc.SketchManager.InsertSketch True
14850     Set feature = NewestFeature()
14851     Remember "axis_circle", feature
14852     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
14853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14855     doc.ClearSelection2 True
14856     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
14857     Remember "curve", feature
14858     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
14859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14861     doc.ClearSelection2 True
14862     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
14863     Remember "profile_plane", feature
14864     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
14865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14867     doc.ClearSelection2 True
14868     StartSketchOnFeature Ref("profile_plane")
14869     VerifyProfilePlane
14870     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
14871     ProfileCentre p
14872     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
14873     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14875     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
14876     EndEntity
14877     Require segment, "Sketch entity creation failed"
14878     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
14879     PierceCircle segment, Ref("curve")
14880     profileCircleRadius = 0.001#
14881     DiagCircleCentre segment
14882     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
14884     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14886     doc.SketchManager.InsertSketch True
14887     Set feature = NewestFeature()
14888     Remember "profile", feature
14889     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
14890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14892     doc.ClearSelection2 True
14893     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
14894     Remember "4", feature
End Sub

Private Sub Build146()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
14901     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
14902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14904     doc.ClearSelection2 True
14905     StartSketch "XZ", Nothing, 0.0#
14906     p = LocalPoint(0.0#, 0.0#, 0.0#)
14907     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
14908     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14910     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
14911     EndEntity
14912     Require segment, "Sketch entity creation failed"
14913     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
14915     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14917     doc.SketchManager.InsertSketch True
14918     Set feature = NewestFeature()
14919     Remember "axis_circle", feature
14920     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
14921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14923     doc.ClearSelection2 True
14924     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
14925     Remember "curve", feature
14926     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
14927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14929     doc.ClearSelection2 True
14930     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
14931     Remember "profile_plane", feature
14932     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
14933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14935     doc.ClearSelection2 True
14936     StartSketchOnFeature Ref("profile_plane")
14937     VerifyProfilePlane
14938     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
14939     ProfileCentre p
14940     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
14941     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14943     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
14944     EndEntity
14945     Require segment, "Sketch entity creation failed"
14946     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
14947     PierceCircle segment, Ref("curve")
14948     profileCircleRadius = 0.001#
14949     DiagCircleCentre segment
14950     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
14952     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14954     doc.SketchManager.InsertSketch True
14955     Set feature = NewestFeature()
14956     Remember "profile", feature
14957     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
14958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14960     doc.ClearSelection2 True
14961     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
14962     Remember "4", feature
End Sub

Private Sub Build147()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
14969     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
14970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14972     doc.ClearSelection2 True
14973     StartSketch "XZ", Nothing, 0.0#
14974     p = LocalPoint(0.0#, 0.0#, 0.0#)
14975     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
14976     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
14978     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
14979     EndEntity
14980     Require segment, "Sketch entity creation failed"
14981     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
14983     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
14985     doc.SketchManager.InsertSketch True
14986     Set feature = NewestFeature()
14987     Remember "axis_circle", feature
14988     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
14989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14991     doc.ClearSelection2 True
14992     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
14993     Remember "curve", feature
14994     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
14995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
14997     doc.ClearSelection2 True
14998     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
14999     Remember "profile_plane", feature
15000     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
15001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15003     doc.ClearSelection2 True
15004     StartSketchOnFeature Ref("profile_plane")
15005     VerifyProfilePlane
15006     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
15007     ProfileCentre p
15008     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
15009     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
15011     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
15012     EndEntity
15013     Require segment, "Sketch entity creation failed"
15014     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
15015     PierceCircle segment, Ref("curve")
15016     profileCircleRadius = 0.001#
15017     DiagCircleCentre segment
15018     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
15020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
15022     doc.SketchManager.InsertSketch True
15023     Set feature = NewestFeature()
15024     Remember "profile", feature
15025     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
15026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15028     doc.ClearSelection2 True
15029     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
15030     Remember "4", feature
End Sub

Private Sub Build148()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
15037     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
15038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15040     doc.ClearSelection2 True
15041     StartSketch "XZ", Nothing, 0.0#
15042     p = LocalPoint(0.0#, 0.0#, 0.0#)
15043     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
15044     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
15046     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
15047     EndEntity
15048     Require segment, "Sketch entity creation failed"
15049     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
15051     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
15053     doc.SketchManager.InsertSketch True
15054     Set feature = NewestFeature()
15055     Remember "axis_circle", feature
15056     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
15057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15059     doc.ClearSelection2 True
15060     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
15061     Remember "curve", feature
15062     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
15063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15065     doc.ClearSelection2 True
15066     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
15067     Remember "profile_plane", feature
15068     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
15069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15071     doc.ClearSelection2 True
15072     StartSketchOnFeature Ref("profile_plane")
15073     VerifyProfilePlane
15074     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
15075     ProfileCentre p
15076     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
15077     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
15079     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
15080     EndEntity
15081     Require segment, "Sketch entity creation failed"
15082     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
15083     PierceCircle segment, Ref("curve")
15084     profileCircleRadius = 0.001#
15085     DiagCircleCentre segment
15086     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
15088     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
15090     doc.SketchManager.InsertSketch True
15091     Set feature = NewestFeature()
15092     Remember "profile", feature
15093     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
15094     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15096     doc.ClearSelection2 True
15097     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
15098     Remember "4", feature
End Sub

Private Sub Build149()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
15105     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
15106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15108     doc.ClearSelection2 True
15109     StartSketch "XZ", Nothing, 0.0#
15110     p = LocalPoint(0.0#, 0.0#, 0.0#)
15111     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
15112     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
15114     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
15115     EndEntity
15116     Require segment, "Sketch entity creation failed"
15117     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
15119     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
15121     doc.SketchManager.InsertSketch True
15122     Set feature = NewestFeature()
15123     Remember "axis_circle", feature
15124     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
15125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15127     doc.ClearSelection2 True
15128     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
15129     Remember "curve", feature
15130     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
15131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15133     doc.ClearSelection2 True
15134     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
15135     Remember "profile_plane", feature
15136     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
15137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15139     doc.ClearSelection2 True
15140     StartSketchOnFeature Ref("profile_plane")
15141     VerifyProfilePlane
15142     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
15143     ProfileCentre p
15144     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
15145     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
15147     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
15148     EndEntity
15149     Require segment, "Sketch entity creation failed"
15150     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
15151     PierceCircle segment, Ref("curve")
15152     profileCircleRadius = 0.001#
15153     DiagCircleCentre segment
15154     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
15156     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
15158     doc.SketchManager.InsertSketch True
15159     Set feature = NewestFeature()
15160     Remember "profile", feature
15161     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
15162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15164     doc.ClearSelection2 True
15165     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
15166     Remember "4", feature
End Sub

Private Sub Build150()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
15175     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
15176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15178     doc.ClearSelection2 True
15179     StartSketch "XZ", Nothing, 0.0#
15180     p = LocalPoint(0.0#, 0.0#, 0.0#)
15181     q = LocalPoint(0.04#, 0.0#, 0.0#)
15182     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
15183     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
15185     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
15186     EndEntity
15187     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
15189     segment.ConstructionGeometry = False
15190     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
15191     p = LocalPoint(0.04#, 0.0#, 0.0#)
15192     q = LocalPoint(0.04#, 0.0#, 0.005#)
15193     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
15194     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
15196     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
15197     EndEntity
15198     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
15200     segment.ConstructionGeometry = False
15201     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
15202     p = LocalPoint(0.04#, 0.0#, 0.005#)
15203     q = LocalPoint(0.005#, 0.0#, 0.005#)
15204     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
15205     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
15207     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
15208     EndEntity
15209     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
15211     segment.ConstructionGeometry = False
15212     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
15213     p = LocalPoint(0.005#, 0.0#, 0.005#)
15214     q = LocalPoint(0.005#, 0.0#, 0.03#)
15215     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
15216     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
15218     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
15219     EndEntity
15220     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
15222     segment.ConstructionGeometry = False
15223     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
15224     p = LocalPoint(0.005#, 0.0#, 0.03#)
15225     q = LocalPoint(0.0#, 0.0#, 0.03#)
15226     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
15227     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
15229     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
15230     EndEntity
15231     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
15233     segment.ConstructionGeometry = False
15234     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
15235     p = LocalPoint(0.0#, 0.0#, 0.03#)
15236     q = LocalPoint(0.0#, 0.0#, 0.0#)
15237     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
15238     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
15240     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
15241     EndEntity
15242     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
15244     segment.ConstructionGeometry = False
15245     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
15247     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
15249     doc.SketchManager.InsertSketch True
15250     Set feature = NewestFeature()
15251     Remember "0", feature
15252     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
15253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15255     doc.ClearSelection2 True
15256     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
15258     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
15260     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
15261     Remember "1", feature
15262     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
15263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15265     doc.ClearSelection2 True
15266     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
15267     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
15269     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
15270     Remember "2", feature
End Sub

Private Sub Build151()
    Dim feature As Object
15275     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
15276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
15278     doc.ClearSelection2 True
15279     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
15280     Set feature = doc
15281     Remember "0", feature
End Sub
