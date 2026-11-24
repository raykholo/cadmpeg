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
168     On Error GoTo Fatal
169     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
171     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
173     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
175     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
176         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
177             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
179             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
183     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
184     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
186     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
188     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
189     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
191     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
193     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
194     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
196     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
198     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
199     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
201     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
203     revision = app.RevisionNumber()
204     pieces = Split(revision, ".")
205     swMajor = CLng(pieces(0))
206     version = CStr(CLng(pieces(0)) + 1992)
207     build = "0"
208     If UBound(pieces) > 0 Then
209         build = pieces(1)
210         For i = 2 To UBound(pieces)
211             build = build & "-" & pieces(i)
        Next i
    End If
214     target = OUTPUT_FOLDER
215     Set fs = CreateObject("Scripting.FileSystemObject")
216     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
219         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
221         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
224     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
226     folder = fs.BuildPath(target, root)
227     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
229     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
230         attempt = attempt + 1
231         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
233         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
236     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
238     oldStep = app.GetUserPreferenceIntegerValue(78)
239     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
241     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
242     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
244     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
245     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
246     Set skipBuilt = CreateObject("Scripting.Dictionary")
247     runBuild = build
248     runVersion = version
249     ScanCrashes target, root, folder, version, build
250     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
251         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
253         FindBuilt target, root, version, build
254         ResolveSkips folder
    End If
256     For i = 0 To 108 - 1
    stepLabel = currentIdentity & ": Exists"
258         If skipBuilt.Exists(DesignId(i)) Then
259             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
261             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
264     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
266     Set shellApp = CreateObject("WScript.Shell")
267     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
271     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
272     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
273     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
275     AppendLog folder, "setup", "finish", 0, 0, finishText
276     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
277     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
280     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
281     On Error Resume Next
282     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
283     Resume Cleanup
Cleanup:
285     On Error Resume Next
286     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
288     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
289     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
290     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
292     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
293     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
294     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
296     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
297     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
298     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
300     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
301     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
302     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
304     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
305     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
306     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
307     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
309     If Len(finalMessage) > 0 Then
310         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
314         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
315         Err.Clear
316         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
321     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
326     noun = "recipes"
327     If total = 1 Then noun = "recipe"
328     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
329     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
339     On Error GoTo Failed
340     Set doc = Nothing
341     Set loadedDocs = Nothing
342     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
343     attemptErrorsSaved = False
344     started = Timer
345     identity = DesignId(index)
346     currentIdentity = identity
347     Set mitigations = CreateObject("Scripting.Dictionary")
348     Set primaryFailures = CreateObject("Scripting.Dictionary")
349     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
350     matrixLogged = False
351     drivenCount = 0
352     Set widthDimension = Nothing
353     apiInputs = "": callInputs = ""
354     stepLabel = identity & ": preflight"
355     status = "failed"
356     files = "[]"
357     currentFolder = folder
358     message = Unsupported(index)
359     If Len(message) = 0 Then message = MissingDependency(index, folder)
360     If Len(message) = 0 Then message = VersionGate(index, major)
361     If major < 26 Then message = "needs SolidWorks 2018+"
362     If Len(message) > 0 Then
363         status = "not_scripted"
364         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
367     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
368         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
369         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
370         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
372         AttemptDesign index, folder, True
373         ClearMarker folder
374         status = "ok"
375         files = attemptFiles
    Else
377         RunProbes index, folder, started, status, message, files
    End If
379     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
382     ClearMarker folder
383     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
384     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
385     status = "failed"
386     files = "[]"
387     Resume Finished
Finished:
389     On Error GoTo ReportFailed
390     priorRows = resultRows
391     If Len(priorRows) > 0 Then priorRows = priorRows & ","
392     GoSub PersistRow
393     On Error GoTo CleanupFailed
394     EndEntity
395     If status <> "ok" Then
396         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
398         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
400         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
402         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
404         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
406         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
408     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
410         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
412         app.CloseDoc doc.GetTitle()
    End If
414     Set doc = Nothing
415     If Not loadedDocs Is Nothing Then
416         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
418             app.CloseDoc CStr(title)
        Next title
    End If
421     Set loadedDocs = Nothing
422     On Error GoTo ReportFailed
423     GoSub PersistRow
424     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
425     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
428     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
429     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
430     status = "failed"
431     files = "[]"
432     GoSub PersistRow
433     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
436     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
438     elapsed = Timer - started
439     If elapsed < 0 Then elapsed = elapsed + 86400#
440     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
444     If CandidateCount(index) > 0 And status <> "not_scripted" Then
445         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
447     resultRow = resultRow & "}"
448     resultRows = priorRows & resultRow
449     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
450     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
455     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
457     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
459     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
461     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
463     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
465     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
467     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
473     i = 1
474     Do While i <= Len(row)
475         c = Mid$(row, i, 1)
476         If c = "{" Then
477             depth = depth + 1
        ElseIf c = "}" Then
479             depth = depth - 1
        ElseIf c = Chr$(34) Then
481             token = ""
482             i = i + 1
483             Do While i <= Len(row)
484                 c = Mid$(row, i, 1)
485                 If c = "\" Then
486                     i = i + 1
487                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
489                     Exit Do
                Else
491                     token = token & c
                End If
493                 i = i + 1
            Loop
495             j = i + 1
496             Do While j <= Len(row) And Mid$(row, j, 1) = " "
497                 j = j + 1
            Loop
499             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
500             If isKey And token = key Then
501                 j = j + 1
502                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
503                     j = j + 1
                Loop
505                 If Mid$(row, j, 1) = Chr$(34) Then
506                     j = j + 1
507                     Do While j <= Len(row)
508                         c = Mid$(row, j, 1)
509                         If c = "\" Then
510                             j = j + 1
511                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
513                             Exit Do
                        Else
515                             JsonRowValue = JsonRowValue & c
                        End If
517                         j = j + 1
                    Loop
                End If
520                 Exit Function
            End If
        End If
523         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
531     Set fs = CreateObject("Scripting.FileSystemObject")
532     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
534     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
536         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
538             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
539                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
541                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
542                 depth = 0: inString = False
543                 For i = 1 To Len(text)
544                     c = Mid$(text, i, 1)
545                     If inString Then
546                         If c = "\" Then
547                             i = i + 1
                        ElseIf c = Chr$(34) Then
549                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
552                         inString = True
                    ElseIf c = "{" Then
554                         depth = depth + 1
555                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
557                         depth = depth - 1
558                         If depth = 0 Then
559                             row = Mid$(text, start, i - start + 1)
560                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
562                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
569     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
576     shown = IIf(Len(candidate) > 0, candidate, "-")
577     channel = FreeFile
578     Open folder & "\inprogress.txt" For Output As #channel
579     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
580     Close #channel
581     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
586     On Error Resume Next
587     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
589     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
590     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
599     Set crashedUnits = CreateObject("Scripting.Dictionary")
600     Set fs = CreateObject("Scripting.FileSystemObject")
601     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
603     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
605         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
607             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
609             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
610             found = False
    stepLabel = currentIdentity & ": FileExists"
612             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
614                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
616                 fs.MoveFile markerPath, knownPath
617                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
619                 fresh = False: found = True
            End If
621             If found Then
622                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
623                 channel = FreeFile
624                 Open knownPath For Input As #channel
625                 Do While Not EOF(channel)
626                     Line Input #channel, textLine
627                     fields = Split(textLine, vbTab)
628                     If UBound(fields) >= 1 Then
629                         sameBuild = True
630                         If UBound(fields) >= 3 Then
631                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
633                         If UBound(fields) >= 4 Then
634                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
637                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
638                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
640                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
641                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
643                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
647                 Close #channel
            End If
        End If
    Next sub1
651     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
657     For i = 0 To 108 - 1
    stepLabel = currentIdentity & ": Exists"
659         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
661     If found = 0 Then
662         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
663         Exit Sub
    End If
665     Do
666         changed = False
667         For i = 0 To 108 - 1
    stepLabel = currentIdentity & ": Exists"
669             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
670                 parts = Split(DependencyIds(i), ",")
671                 For k = 0 To UBound(parts)
672                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
674                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
676                         skipBuilt.Remove dependency
677                         rebuilt = rebuilt & " " & dependency
678                         found = found - 1
679                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
685     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
686     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
690     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
695     currentIdentity = identity
696     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
698     If Len(resultRows) > 0 Then resultRows = resultRows & ","
699     resultRows = resultRows & row
700     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
701     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
706     needle = """status"":" & Quote(status) & ",""error"""
707     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
715     identity = currentIdentity
716     BeginUnit folder, identity, probeCandidate
717     matrixLogged = False
718     drivenCount = 0
719     Set widthDimension = Nothing
720     probeNote = ""
721     Set refs = CreateObject("Scripting.Dictionary")
722     Set components = CreateObject("Scripting.Dictionary")
723     Set stateChecks = New Collection
724     Set loadedDocs = New Collection
725     Set lastFeature = Nothing
726     If IsDrawing(index) Then
727         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
729         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
731         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
732         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
733         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
735         loadedDocs.Add model.GetTitle()
    Else
737         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
740     Set doc = app.NewDocument(template, 0, 0#, 0#)
741     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
743     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
745     attemptOldErrors = doc.ShowFeatureErrorDialog
746     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
748     doc.ShowFeatureErrorDialog = False
749     BuildDesign index
750     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
752         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
754     VerifyEquations
755     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
756     Set fs = CreateObject("Scripting.FileSystemObject")
757     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
758     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
759     attemptFiles = "[]"
760     If Not saveResult Then Exit Sub
761     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
763     SaveFile fs.BuildPath(folder, native)
764     If IsDrawing(index) Then
765         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
767         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
769         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
771         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
774     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
776         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
778         app.CloseDoc doc.GetTitle()
779         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
781         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
783     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
789     On Error GoTo Failed
790     helixStartKnown = False
791     helixEndKnown = False
792     AttemptDesign index, folder, saveResult
793     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
796     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
797     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
803     On Error GoTo Failed
804     If doc Is Nothing Then entityModeSaved = False
805     EndEntity
806     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
808         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
810         app.CloseDoc doc.GetTitle()
    End If
812     Set doc = Nothing
813     attemptErrorsSaved = False
814     If Not loadedDocs Is Nothing Then
815         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
817             app.CloseDoc CStr(title)
        Next title
    End If
820     Set loadedDocs = Nothing
821     Exit Sub
Failed:
823     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
824     Set doc = Nothing
825     Set loadedDocs = Nothing
826     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
831     Set fs = CreateObject("Scripting.FileSystemObject")
832     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
834         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
840     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
841     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
842     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
851     count = CandidateCount(index)
852     probesJson = ""
853     probeKept = ""
854     status = "failed"
855     For k = 1 To count
856         itemName = CandidateName(index, k)
857         elapsed = Timer - started
858         If elapsed < 0 Then elapsed = elapsed + 86400#
859         If kept And elapsed > PROBE_SECONDS Then
860             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
861             entry = ProbeEntry(itemName, False, failure, "")
862             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
864             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
865             entry = ProbeEntry(itemName, False, failure, "")
866             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
867             If Len(summary) > 0 Then summary = summary & " | "
868             summary = summary & itemName & ": " & failure
        Else
870             probeCandidate = itemName
871             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
873                 Set mitigations = CreateObject("Scripting.Dictionary")
874                 Set primaryFailures = CreateObject("Scripting.Dictionary")
875                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
877             failure = TryAttempt(index, folder, Not kept)
878             ReleaseAttempt folder
879             ClearMarker folder
880             probeCandidate = ""
881             If Len(failure) = 0 Then
882                 entry = ProbeEntry(itemName, True, "", probeNote)
883                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
884                 If Not kept Then
885                     kept = True
886                     probeKept = Left$(itemName, 60)
887                     files = attemptFiles
888                     Set keptMitigations = mitigations
889                     Set keptPrimary = primaryFailures
890                     Set keptFallback = fallbackSuccesses
                End If
            Else
893                 entry = ProbeEntry(itemName, False, failure, probeNote)
894                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
895                 If Len(summary) > 0 Then summary = summary & " | "
896                 summary = summary & itemName & ": " & failure
897                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
900         If k <= 20 Then
901             If Len(probesJson) > 0 Then probesJson = probesJson & ","
902             probesJson = probesJson & entry
        End If
    Next k
905     If kept Then
906         status = "ok"
907         Set mitigations = keptMitigations
908         Set primaryFailures = keptPrimary
909         Set fallbackSuccesses = keptFallback
    Else
911         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
918     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
919     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
924     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
926     TryTopologySelect = topology.Select4(appendSelection, data)
927     Exit Function
Failed:
929     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
934     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
935     mitigations(itemName) = mitigations(itemName) + 1
936     If primaryFailed Then
937         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
938         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
939         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
945     For Each itemName In mitigations.Keys
946         If Len(entries) > 0 Then entries = entries & " "
947         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
948         If primaryFailures.Exists(itemName) Then
949             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
952     If Len(entries) = 0 Then entries = "none"
953     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
958     For Each itemName In mitigations.Keys
959         If Len(entries) > 0 Then entries = entries & ","
960         counts = "{""count"":" & CStr(mitigations(itemName))
961         If primaryFailures.Exists(itemName) Then
962             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
964         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
966     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
971     channel = FreeFile
972     Open folder & "\FixtureBuilder.log" For Append As #channel
973     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
976     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
981     Set fs = CreateObject("Scripting.FileSystemObject")
982     If Len(tried) > 0 Then tried = tried & "; "
983     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
985     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
992     Set fs = CreateObject("Scripting.FileSystemObject")
993     Select Case kind
        Case "part"
995             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
997             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
999             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1001     If Len(override) > 0 Then
1002         candidate = TryTemplate(override, tried)
1003         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1006     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1007     If Len(defaultTemplate) > 0 Then
1008         candidate = TryTemplate(defaultTemplate, tried)
1009         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1012     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
1014     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
1016     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1018     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1020     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1022     extension = fs.GetExtensionName(filename)
1023     For Each folder In Split(folders, ";")
1024         folder = Trim$(CStr(folder))
1025         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1027             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1028             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1030             match = fs.BuildPath(folder, "*." & extension)
1031             If Len(tried) > 0 Then tried = tried & "; "
1032             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1034             If fs.FolderExists(folder) Then
1035                 match = Dir$(match)
1036                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1038                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1039                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1040                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1045     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1049     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1055     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1056     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1062     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1064     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1066     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1068     Set manager = doc.Extension.CustomPropertyManager("")
1069     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1071         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1073         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1076     configs = doc.GetConfigurationNames()
1077     If Not IsEmpty(configs) Then
1078         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1080             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1081             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1083                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1085                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1093     text = Replace(text, "\", "\\")
1094     text = Replace(text, Chr$(34), "\" & Chr$(34))
1095     text = Replace(text, vbCr, "\r")
1096     text = Replace(text, vbLf, "\n")
1097     text = Replace(text, vbTab, "\t")
1098     For code = 0 To 31
1099         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1101     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1106     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1107     Set regex = CreateObject("VBScript.RegExp")
1108     regex.Global = True
1109     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1110     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1115     Set stream = CreateObject("ADODB.Stream")
1116     stream.Type = 2
1117     stream.Charset = "utf-8"
1118     stream.Open
1119     stream.WriteText text
1120     stream.Position = 0
1121     stream.Type = 1
1122     stream.Position = 3
1123     Set binaryStream = CreateObject("ADODB.Stream")
1124     binaryStream.Type = 1
1125     binaryStream.Open
1126     stream.CopyTo binaryStream
1127     binaryStream.SaveToFile path, 2
1128     binaryStream.Close
1129     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1133     If itemName = "last" Then
1134         Set Ref = lastFeature
    Else
1136         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1141     Require feature, "Feature API returned no feature"
1142     Set lastFeature = feature
1143     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1145     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1149     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1153     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1159     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1161     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1163     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1166     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1168     If TypeOf entity Is SldWorks.SketchSegment Then
1169         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1171         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1173         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1177         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1178         selected = TryTopologySelect(topology, appendSelection, data)
1179         afterSelect = before
1180         If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1182             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1183             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1184             If Select4Grew(appendSelection, before, afterSelect) Then
1185                 RecordMitigation "select4-false-but-selected", True
1186                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1187                 selected = True
            End If
        End If
1190         If Not selected Then
1191             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1193             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1194                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1196             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1204     If appendSelection Then
1205         Select4Grew = (after = before + 1)
    Else
1207         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1216     If Not appendSelection Then Exit Function
1217     RecordMitigation "multiselect2-append-count", True
1218     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1219     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1220     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1221     If after <> before + 1 Then Exit Function
1222     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1223     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1229     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1230     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1231     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1232     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1239     callInputs = kind & " point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    stepLabel = currentIdentity & ": GetBodies2"
1241     bodies = PartDocument(doc).GetBodies2(0, False)
1242     If Not IsEmpty(bodies) Then
1243         For Each body In bodies
1244             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1246                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1249                 entities = body.GetEdges()
            End If
1251             If Not IsEmpty(entities) Then
1252                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1254                     closeFlag = entity.GetClosestPointOn(x, y, z)
1255                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1256                     matches = False
1257                     If distance <= 0.0000001 ^ 2 Then
1258                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1260                             normal = entity.Normal
1261                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1264                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1266                             tangent = curve.Evaluate2(closeFlag(3), 1)
1267                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1268                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1271                     If matches Then
1272                         count = count + 1
1273                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1279     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1285     doc.ClearSelection2 True
1286     If Not face Is Nothing Then
1287         sketchPlane = "face"
1288         Pick face, False, 0
    Else
1290         sketchPlane = plane
1291         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1293         Set feature = doc.FirstFeature()
1294         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1296             If feature.GetTypeName2() = "RefPlane" Then
1297                 If count = wanted Then Exit Do
1298                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1301             Set feature = feature.GetNextFeature()
        Loop
1303         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1305         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1306         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1308             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1309             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1311             doc.ClearSelection2 True
1312             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1314             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1318     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1320     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1325     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1327     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1328     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1329     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1331     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1333     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1334     Require active, "Assembly activation failed"
1335     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1337     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1338     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1340     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1341     Set components(itemName) = component
1342     Ground component, grounded
1343     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1348     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1350     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1351     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1353         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1356         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1362     Set assemblyDoc = doc
1363     On Error GoTo Failed
1364     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1366     Set doc = component.GetModelDoc2()
1367     Require doc, "Component model is not loaded"
1368     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1369     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1371     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1372     Require ComponentGeom, "Component entity mapping failed"
1373     Exit Function
Failed:
1375     message = "(line " & CStr(Erl) & "): " & Err.Description
1376     Set doc = assemblyDoc
1377     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1385     If Left$(probeCandidate, 4) <> "face" Then
1386         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1387         Exit Function
    End If
1389     Set assemblyDoc = doc
1390     On Error GoTo Failed
1391     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1393     Set doc = component.GetModelDoc2()
1394     Require doc, "Component model is not loaded"
1395     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1396     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1398     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1400     faces = edge.GetTwoAdjacentFaces2()
1401     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1402     For i = LBound(faces) To UBound(faces)
1403         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1405         normal = face.Normal
1406         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1408         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1409             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1410             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1412                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1413                 Exit For
            End If
        End If
    Next i
1417     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1418     Exit Function
Failed:
1420     message = "(line " & CStr(Erl) & "): " & Err.Description
1421     Set doc = assemblyDoc
1422     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1427     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1431     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1437     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1438     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1442         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1444         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1445         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1446         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1447         upper = 0#
1448         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1450         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1451         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1454     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1455     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1465     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1467     bodies = PartDocument(doc).GetBodies2(0, False)
1468     If Not IsEmpty(bodies) Then
1469         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1471             entities = body.GetFaces()
1472             If Not IsEmpty(entities) Then
1473                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1475                     closeFlag = entity.GetClosestPointOn(x, y, z)
1476                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1478                         Set surface = entity.GetSurface()
1479                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1481                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1483                                 params = surface.CylinderParams
1484                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1485                                 If length > 0 Then
1486                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1487                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1488                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1489                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1490                                     If size > 0.000000001 Then
1491                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1492                                             count = count + 1
1493                                             Set CylinderFace = entity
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
1504     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1509     Set assemblyDoc = doc
1510     On Error GoTo Failed
1511     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1513     Set doc = component.GetModelDoc2()
1514     Require doc, "Component model is not loaded"
1515     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1516     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1518     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1519     Require ComponentCylinderGeom, "Component entity mapping failed"
1520     Exit Function
Failed:
1522     message = "(line " & CStr(Erl) & "): " & Err.Description
1523     Set doc = assemblyDoc
1524     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1533     box = component.GetBox(False, False)
1534     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1535     If nx <> 0 Then
1536         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1538         index = 1: sign = ny: plane = py
    Else
1540         index = 2: sign = nz: plane = pz
    End If
1542     a = sign * (box(index) - plane)
1543     b = sign * (box(index + 3) - plane)
1544     low = a: high = b
1545     If b < a Then
1546         low = b: high = a
    End If
1548     centre = (low + high) / 2
1549     If wantOutside Then
1550         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1552         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1554     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1561     Set surface = entity.GetSurface()
1562     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1564     params = surface.CylinderParams
1565     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1566     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1571     For Each item In values
1572         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1578     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1580     For Each key In components.Keys
1581         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1583         map(CStr(key)) = CStr(component.Name2)
    Next key
1585     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1596     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1597         RecordMitigation "showconfiguration-already-active", False, True
1598         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1601     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1603     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1604     If nowActive = configName Then
1605         If Not shown Then
1606             RecordMitigation "showconfiguration-false-but-active", True, True
1607             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1609         Exit Sub
    End If
1611     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1620     Set configManager = doc.ConfigurationManager
1621     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1623     existing = doc.GetConfigurationNames()
1624     If Not IsEmpty(existing) Then
1625         For Each item In existing
1626             If Len(names) > 0 Then names = names & ", "
1627             names = names & CStr(item)
1628             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1632     Set config = configManager.ActiveConfiguration
1633     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1635     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1638     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1639     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1641     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1643     If config.Name <> configName Then
1644         RecordMitigation "configuration-activate-after-add", True, True
1645         ActivateConfiguration doc, configName, "the new configuration"
1646         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1648     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1651         instance = CStr(components(CStr(item)).Name2)
1652         statuses = ""
1653         For attempt = 0 To 1
1654             If attempt = 1 Then
1655                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1657                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1660             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1662             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1663             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1664             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1666             status = component.SetSuppression2(0)
1667             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1668             If status = swSuppressionChangeOk Then
1669                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1670                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1671                 Exit For
            End If
        Next attempt
1674         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1676     wanted = master
1677     If requestedActive <> "master" Then wanted = configName
1678     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1680     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1682     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1683     Set entry = CreateObject("Scripting.Dictionary")
1684     entry("kind") = "configuration"
1685     entry("master") = master
1686     entry("name") = configName
1687     entry("active") = wanted
1688     entry("targets") = targets
1689     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1691     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1699     Set configManager = doc.ConfigurationManager
1700     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1702     Set config = configManager.ActiveConfiguration
1703     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1705     states = config.GetDisplayStates()
1706     If Not IsEmpty(states) Then
1707         For Each item In states
1708             If Len(names) > 0 Then names = names & ", "
1709             names = names & CStr(item)
1710             defaultState = CStr(item)
1711             count = count + 1
        Next item
    End If
1714     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1715     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1717     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1719     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1720     For Each item In targets
1721         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1723         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1725         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1727             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1729             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1731             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1732             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1735     wanted = defaultState
1736     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1738     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1739     Set entry = CreateObject("Scripting.Dictionary")
1740     entry("kind") = "display_state"
1741     entry("default") = defaultState
1742     entry("name") = stateName
1743     entry("active") = wanted
1744     entry("targets") = targets
1745     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1747     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1752     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1754     everyComponent = AssemblyDocument(model).GetComponents(True)
1755     If Not IsEmpty(everyComponent) Then
1756         For Each item In everyComponent
1757             Set component = item
    stepLabel = currentIdentity & ": Name2"
1759             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1762     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1770     existing = model.GetConfigurationNames()
1771     For Each item In existing
1772         If Len(names) > 0 Then names = names & ", "
1773         names = names & CStr(item)
1774         count = count + 1
1775         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1777     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1779     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1781     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1783     active = config.Name
1784     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1785     Set instanceMap = entry("components")
1786     For Each item In existing
1787         ActivateConfiguration model, CStr(item), "saved configuration"
1788         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1790         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1792             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1793             Set component = parts(CStr(instanceMap(label)))
1794             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1796             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1799     ActivateConfiguration model, active, "saved configuration (reactivating)"
1800     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1805     Set parts = SavedComponents(model)
1806     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1808     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1810         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1811         Set component = parts(CStr(instanceMap(label)))
1812         expected = swComponentVisible
1813         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1815         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1823     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1825     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1827     states = config.GetDisplayStates()
1828     For Each item In states
1829         If Len(names) > 0 Then names = names & ", "
1830         names = names & CStr(item)
1831         count = count + 1
1832         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1834     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1836     CheckVisibility model, entry, CStr(entry("active"))
1837     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1839         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1840         CheckVisibility model, entry, CStr(item)
    Next item
1842     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1849     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1850     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1851     Require model, "The saved assembly could not be reopened to read its states back"
1852     On Error GoTo Failed
1853     For Each entry In stateChecks
1854         If Len(report) > 0 Then report = report & "; "
1855         If CStr(entry("kind")) = "configuration" Then
1856             report = report & ReadBackConfiguration(model, entry)
        Else
1858             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1862     app.CloseDoc model.GetTitle()
1863     CheckSavedStates = "saved file read back: " & report
1864     Exit Function
Failed:
1866     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1868     app.CloseDoc model.GetTitle()
1869     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1874     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1876     Set feature = doc.FirstFeature()
1877     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1879         If feature.GetTypeName2() = "RefPlane" Then
1880             If count = wanted Then Exit Do
1881             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1884         Set feature = feature.GetNextFeature()
    Loop
1886     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1888     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1890     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1891     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1893         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1894         Require feature, "Reference plane failed"
1895         Set feature = NewestFeature()
    End If
1897     Require feature, "Reference plane failed"
1898     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1906     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1908     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1909     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1911     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1913     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1915     doc.ClearSelection2 True
1916     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1918     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1919     Set WorldAxis = NewestFeature()
1920     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1926     Set vertex = edge.GetStartVertex()
1927     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1929     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1931     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1932     For i = 0 To 1
1933         Set vertex = vertices(i)
1934         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1936         point = vertex.GetPoint()
1937         If PointDistance(point, startPoint) <= 0.0000001 Then
1938             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1940             radii(i) = endRadius
        Else
1942             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1945     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1946     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1950     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1956     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1957     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1959     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1964     ReDim result(LBound(values) To UBound(values))
1965     For i = LBound(values) To UBound(values)
1966         result(i) = CDbl(values(i))
    Next i
1968     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1973     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1975     Set point = app.GetMathUtility().CreatePoint(coordinates)
1976     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1978     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1980     Set point = point.MultiplyTransform(sketchTransform)
1981     Require point, "Math point transform failed"
    ' Revisions 34.4.0 and 31.5.0 (SolidWorks 2023) both returned (0,0,0) off the XY plane.
    ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1985     values = point.ArrayData
1986     RecordMitigation "arraydata-copy-always"
1987     If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1988         LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
    Else
1990         LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2001     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2002     matrix = TransformValues(sketchTransform)
2003     If Not MatrixUsable(matrix) Then Exit Function
2004     localValues = MatrixPoint(matrix, x, y, z)
    ' All three coordinates: cvl's revision 31.5.0 W01f centre was off the profile plane (sketch z -7.9e-4 m).
2006     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2 + (localValues(2) - CDbl(values(2))) ^ 2) <= 0.000000001 Then Exit Function
2007     RecordMitigation "localpoint-arraydata-mismatch"
2008     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2011     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2020     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2021     If planar Then
2022         mapped = PlaneMap(x, y, z)
2023         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2024             RecoverLocalPoint = mapped
2025             Exit Function
        End If
    End If
2028     RecordMitigation "localpoint-zero-detected"
2029     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2030     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2031     If Not matrixLogged Then
2032         If IsArray(matrix) Then
2033             note = note & " matrix=" & NumberList(matrix)
        Else
2035             note = note & " matrix=unavailable"
        End If
2037         matrixLogged = True
    End If
2039     If MatrixUsable(matrix) Then
2040         localValues = MatrixPoint(matrix, x, y, z)
2041         If planar Then
2042             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2043                 RecordMitigation "localpoint-matrix-mismatch"
2044                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2045                 localValues = Empty
            End If
        End If
2048         If IsArray(localValues) Then
2049             RecordMitigation "localpoint-matrix"
2050             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2051             RecoverLocalPoint = localValues
2052             Exit Function
        End If
    End If
2055     If planar Then
2056         RecordMitigation "localpoint-planemap"
2057         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2058         RecoverLocalPoint = mapped
2059         Exit Function
    End If
2061     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2062     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2068     On Error GoTo Failed
2069     TransformValues = sketchTransform.ArrayData
2070     Exit Function
Failed:
2072     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2078     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2088     If Not IsArray(matrix) Then Exit Function
2089     first = LBound(matrix)
2090     If UBound(matrix) - first < 12 Then Exit Function
2091     For i = 0 To 12
2092         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2094     For i = 0 To 2
2095         For j = 0 To 2
2096             dot = 0#
2097             For k = 0 To 2
2098                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2100             expected = 0#
2101             If i = j Then expected = 1#
2102             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2105     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2111     first = LBound(matrix)
2112     scaleFactor = CDbl(matrix(first + 12))
2113     For j = 0 To 2
2114         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2116     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2121     For i = LBound(values) To UBound(values)
2122         If i > LBound(values) Then text = text & ","
2123         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2125     NumberList = text
End Function

Private Sub BeginEntity()
2129     oldAddToDB = doc.SketchManager.AddToDB
2130     entityModeSaved = True
2131     doc.SketchManager.AddToDB = True
2132     RecordMitigation "addtodb-always"
2133     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2137     If Not entityModeSaved Then Exit Sub
2138     doc.SketchManager.AddToDB = oldAddToDB
2139     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2147     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2149     Set display = doc.AddDimension2(x, y, z)
2150     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2152     Set value = display.GetDimension2(0)
2153     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2155     value.SystemValue = size
2156     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2163     Set equations = doc.GetEquationMgr()
2164     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2166     index = equations.Add2(equations.GetCount(), text, True)
2167     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2173     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2175     text = """" & target.FullName & """ = " & rightSide
2176     AddEquation text
2177     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2178     Set drivenDimensions(drivenCount) = target
2179     drivenExpected(drivenCount) = expected
2180     drivenLabels(drivenCount) = label & ": " & text
2181     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2186     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2188         measured = drivenDimensions(i).SystemValue
2189         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2197     Set feature = doc.FeatureByPositionReverse(0)
2198     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2200         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2202     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2208     Set feature = doc.FirstFeature()
2209     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2211         If feature.GetTypeName2() = wanted Then
2212             Set FindFeature = feature
2213             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2216         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2222     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2223     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
2230     On Error Resume Next
    stepLabel = currentIdentity & ": CreateMassProperty2" & " " & apiInputs & " " & callInputs
2232     Set massProperty = doc.Extension.CreateMassProperty2()
2233     If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": UseSystemUnits"
2235     massProperty.UseSystemUnits = True
2236     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": AccuracyLevel"
2238     massProperty.AccuracyLevel = 2
2239     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": IncludeHiddenBodiesOrComponents"
2241     massProperty.IncludeHiddenBodiesOrComponents = True
2242     Err.Clear
    stepLabel = currentIdentity & ": Recalculate"
2244     massProperty.Recalculate
2245     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": Volume"
2247     value = CDbl(massProperty.Volume) * 1000000000#
2248     If Err.Number <> 0 Then GoTo Finish
2249     If value > 0 Then AccurateVolume = value
Finish:
2251     If Err.Number <> 0 Then failure = CleanError(Err.Description)
2252     Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
2258     bodies = SolidBodies()
2259     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2261         properties = body.GetMassProperties(1#)
2262         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2264     volumeBodySum = total * 1000000000#
2265     accurate = AccurateVolume(failure)
2266     volumeFailure = failure
2267     If accurate > 0 Then
2268         volumeRoute = "IMassProperty2.AccuracyLevel=2"
2269         MeasuredVolume = accurate
    Else
2271         volumeRoute = "body-sum"
2272         MeasuredVolume = volumeBodySum
    End If
2274     volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2280     bodies = SolidBodies()
2281     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2283         properties = body.GetMassProperties(1#)
2284         total = total + CDbl(properties(LBound(properties) + 3))
2285         For i = 0 To 2
2286             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2289     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2290     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2297     direction(axisIndex) = side
2298     bodies = SolidBodies()
2299     first = True
2300     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2302         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2303         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2308         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2309         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2315     measured = MeasuredVolume()
2316     tolerance = 0.0001 * Abs(expected)
2317     If tolerance < 0.05 Then tolerance = 0.05
2318     AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
2319     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2320     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2325     measured = MeasuredExtreme(axisIndex, side)
2326     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2327     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2328     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2333     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2334     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2335     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
    Dim flangeFeature As Object, flangeData As Object
2341     Set feature = FindFeature("SheetMetal")
2342     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2344     Set sheetData = feature.GetDefinition()
2345     Require sheetData, "Sheet-Metal feature data unavailable"
    ' S02j: an Edge-Flange with its own bend radius / bend allowance is what the portal reads, so it is what is checked.
2347     Set flangeFeature = FindFeature("EdgeFlange")
    stepLabel = currentIdentity & ": GetDefinition"
2349     If Not flangeFeature Is Nothing Then Set flangeData = flangeFeature.GetDefinition()
2350     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius"
    stepLabel = currentIdentity & ": BendRadius"
2354             measured = sheetData.BendRadius * 1000#
2355             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2357                 If Not flangeData.UseDefaultBendRadius Then measured = flangeData.BendRadius * 1000#
            End If
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2361             Set allowance = sheetData.GetCustomBendAllowance()
2362             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2364                 If Not flangeData.UseDefaultBendAllowance Then Set allowance = flangeData.GetCustomBendAllowance()
            End If
2366             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2368             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2370             measured = allowance.KFactor
    End Select
2372     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2373     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2377     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2378     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2384     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2386         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2387         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2389         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2391         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2394     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2396     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2397     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2407     baseRoute = ""
2408     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2409     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2410     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2412     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2413     If Not feature Is Nothing Then
2414         baseRoute = "insert"
2415         Set BaseFlangeFeature = feature
2416         Exit Function
    End If
2418     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2422     RecordMitigation "baseflange-doc-example", True, True
2423     PrepareBaseFlange profileFeature, kFactor, False
2424     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2426     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2427     If Not feature Is Nothing Then
2428         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2430         Set sheet = FindFeature("SheetMetal")
2431         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2433         Set sheetData = sheet.GetDefinition()
2434         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2436         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2438         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2440         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2442         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2444         sheetData.ReleaseSelectionAccess
2445         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2446         baseRoute = "insert"
2447         Set BaseFlangeFeature = feature
2448         Exit Function
    End If
2450     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2452     RecordMitigation "baseflange-featuredata", True, True
2453     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2454     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2456     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2457     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2459     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2461     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2464     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2466         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2468         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2471         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2474     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2476     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2478     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2480     Set feature = doc.FeatureManager.CreateFeature(baseData)
2481     If Not feature Is Nothing Then
2482         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2483         baseRoute = "featuredata"
2484         Set BaseFlangeFeature = feature
2485         Exit Function
    End If
2487     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2488     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2494     Set flange = FindFeature("SMBaseFlange")
2495     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2497     Set baseFlangeData = flange.GetDefinition()
2498     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2500     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2501     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2503         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2505         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2508         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2510         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2513     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2515     baseFlangeData.ReleaseSelectionAccess
2516     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2517     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2522     near = MeasuredExtreme(axisIndex, -side)
2523     far = MeasuredExtreme(axisIndex, side)
2524     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2525         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2527         BaseFlangeSide = "wrong"
    Else
2529         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2534     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2539     doc.EditUndo2 1
2540     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2549     Set profileFeature = lastFeature
2550     Require profileFeature, "Base flange profileFeature sketch missing"
2551     origin = planeOffset * 1000#
2552     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2554     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2555     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2556     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2557     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2559         RecordMitigation "baseflange-thicken-reverse", True, True
2560         BaseFlangeUndo
2561         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2562         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2563         If verdict = "ok" Then
2564             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2566             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2569             RecordMitigation "baseflange-reverse-direction", True, True
2570             BaseFlangeUndo
2571             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2572             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2573             If verdict = "ok" Then
2574                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2576                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2579                 RecordMitigation "baseflange-modify-reverse", True, True
2580                 BaseFlangeUndo
2581                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2582                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2583                 For Each member In Array("ReverseThickness", "ReverseDirection")
2584                     If verdict = "ok" Then Exit For
2585                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2586                     FlipBuiltBaseFlange CStr(member), tried
2587                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2588                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2589                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2590                         FlipBuiltBaseFlange CStr(member), tried
2591                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2594                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2595                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2599     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2600     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2609     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2611     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2612     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2614     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2616     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2618     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2620     Set profileSketch = doc.SketchManager.ActiveSketch
2621     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2623     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2624     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2625     If IsArray(spanStart) Then
2626         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2627         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2628         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2632         doc.ClearSelection2 True
2633         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2635         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2637         segments = profileSketch.GetSketchSegments()
2638         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2639         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2641         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2643         Set endPoint = profileLine.GetEndPoint2()
2644         Require startPoint, "Converted flange edge has no start point"
2645         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2647         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2649         pb = Array(endPoint.X, endPoint.Y, 0#)
2650         count = 4
    End If
2652     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2653     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2654     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2655     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2656     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2657     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2658     For i = 0 To count - 2
2659         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2660         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2662         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2663         EndEntity
2664         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2667     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2669     doc.SketchManager.InsertSketch True
2670     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal kFactor As Double) As Object
2674     Set flangeEdges(0) = edge
2675     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2676     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#, kFactor)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object, flangeAllowance As Object
2684     ReDim edges(count - 1)
2685     ReDim sketches(count - 1)
2686     For i = 0 To count - 1
2687         Set edges(i) = flangeEdges(i)
2688         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2691     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2692     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2693     edgeList = edges
2694     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2696     result = flangeData.AddEdges(edgeList, sketchList)
2697     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2699     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2701     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2703     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2705     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2707     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2709     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2711     flangeData.UseDefaultBendAllowance = (kFactor <= 0#)
2712     If kFactor > 0# Then
        ' S02j: the flange's own K-factor (ICustomBendAllowance, SetCustomBendAllowance: both in the 25.5.0 interop, SolidWorks 2017+).
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2715         Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
2716         Require flangeAllowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2718         flangeAllowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2720         flangeAllowance.KFactor = kFactor
    stepLabel = currentIdentity & ": SetCustomBendAllowance"
2722         flangeData.SetCustomBendAllowance flangeAllowance
    End If
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2725     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2727     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2729     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2730     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2732         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2734         flangeData.UseReliefRatio = (reliefMode = 1)
2735         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2737             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2740             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2742             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2746     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2747     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " k_factor=" & NumberList(Array(kFactor)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2749     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2750     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2752     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2753     If radius > 0# Or kFactor > 0# Then FlangeBendReadBack feature, radius, kFactor
2754     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2755         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2757     Set FlangeFeature = feature
End Function

Private Sub FlangeBendReadBack(ByVal feature As Object, ByVal radius As Double, ByVal kFactor As Double)
    ' S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck.
    Dim readData As Object, readAllowance As Object, readText As String, readFailures As String, readK As Double
    stepLabel = currentIdentity & ": GetDefinition"
2764     Set readData = feature.GetDefinition()
2765     Require readData, "Edge flange feature data unavailable for the bend read-back"
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2767     readText = "edge flange bend read-back: UseDefaultBendRadius=" & CStr(readData.UseDefaultBendRadius) & " BendRadius(mm)=" & NumberList(Array(readData.BendRadius * 1000#))
2768     If radius > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2770         If readData.UseDefaultBendRadius Or Abs(readData.BendRadius - radius) > 0.0000001 Then readFailures = readFailures & " bend radius " & NumberList(Array(readData.BendRadius * 1000#)) & " mm (default " & CStr(readData.UseDefaultBendRadius) & "), wanted " & NumberList(Array(radius * 1000#))
    End If
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2773     Set readAllowance = readData.GetCustomBendAllowance()
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2775     readText = readText & "; UseDefaultBendAllowance=" & CStr(readData.UseDefaultBendAllowance)
2776     If readAllowance Is Nothing Then
2777         readText = readText & " allowance=unavailable"
    Else
    stepLabel = currentIdentity & ": KFactor"
2780         readK = readAllowance.KFactor
    stepLabel = currentIdentity & ": Type"
2782         readText = readText & " allowance type=" & CStr(readAllowance.Type) & " KFactor=" & NumberList(Array(readK))
    End If
2784     If kFactor > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2786         If readData.UseDefaultBendAllowance Or readAllowance Is Nothing Then
2787             readFailures = readFailures & " K-factor from the default allowance, wanted " & NumberList(Array(kFactor))
        ElseIf readAllowance.Type <> swBendAllowanceKFactor Or Abs(readK - kFactor) > 0.000001 Then
    stepLabel = currentIdentity & ": Type"
2790             readFailures = readFailures & " K-factor " & NumberList(Array(readK)) & " type " & CStr(readAllowance.Type) & ", wanted " & NumberList(Array(kFactor))
        End If
    End If
2793     AppendLog currentFolder, currentIdentity, "option", 0, 0, readText
2794     If Len(readFailures) > 0 Then Err.Raise 5, , "The flange kept" & readFailures & ": " & readText
End Sub

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2800     If reliefType = swCornerCircularRelief Then
2801         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2803         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2805         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2807         kept = cornerItem.SlotLength
    Else
2809         Exit Sub
    End If
2811     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2818     lengthMode = probeCandidate
2819     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2820     MultiEdgeLength = height
2821     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2822     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2823     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2833     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2835     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2837     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2838     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2840     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2842     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2843     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2847         RecordMitigation "corner-relief-body-scope", True, True
2848         bodyList = SolidBodies()
2849         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2850         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2852         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2854         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2855         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2856         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2857         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2859         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2860         If reliefError = swCornerReliefError_InvalidBody Then
2861             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2863             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2864             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2866             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2868         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2870     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2871     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2872     For index = LBound(corners) To UBound(corners)
2873         Set cornerItem = corners(index)
2874         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2876             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2878             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2880             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2885     For index = LBound(corners) To UBound(corners)
2886         Set cornerItem = corners(index)
2887         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2890     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2891     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2892     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2902     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2904     b = edge.GetEndVertex().GetPoint()
2905     length = PointDistance(a, b)
2906     If kind = "width" Then
2907         If PointDistance(corner, b) < 0.000000001 Then
2908             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2910             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2912         startAt = firstValue: endAt = firstValue + secondValue
    Else
2914         k = 0
2915         For i = 1 To 2
2916             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2918         If b(k) < a(k) Then
2919             swap = a: a = b: b = swap
        End If
2921         startAt = firstValue: endAt = length - secondValue
    End If
2923     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2924     For i = 0 To 2
2925         unit(i) = (b(i) - a(i)) / length
2926         startPoint(i) = a(i) + unit(i) * startAt
2927         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2929     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2936     first = LBound(matrix)
2937     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2938     length = Sqr(du * du + dv * dv)
2939     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2940     nu = -dv / length: nv = du / length
2941     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2942     If component * side < 0 Then
2943         nu = -nu: nv = -nv: component = -component
    End If
2945     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2946     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2957     candidate = probeCandidate
2958     If Len(candidate) = 0 Then candidate = "reverse-false"
2959     reverseSide = (Right$(candidate, 12) = "reverse-true")
2960     before = MeasuredExtreme(hemAxis, 1)
2961     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2962     target(0) = x: target(1) = y: target(2) = z
2963     If Left$(candidate, 15) = "edge-other-face" Then
2964         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2967     doc.ClearSelection2 True
2968     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2969     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2971     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2972     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2974     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2975     after = MeasuredExtreme(hemAxis, 1)
2976     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2977     added = volumeAfter - volumeBefore
2978     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2979     If added < 0.001 Then
2980         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2981         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2983     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2984     middle = before - thickness * 1000# / 2#
2985     delta = centroid - middle
2986     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2987     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2988     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2989     probeNote = noteText
2990     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2995     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2996     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2997         RecordMitigation "hem-edge-at-flange-top", False, True
2998         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3003     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
3013     matrix = view.ModelToViewTransform.ArrayData
3014     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3015     first = LBound(matrix)
3016     For i = 0 To 5
3017         ones = 0
3018         zeros = 0
3019         For j = 0 To 2
3020             If i < 3 Then
3021                 value = CDbl(matrix(first + 3 * i + j))
            Else
3023                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3025             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3026             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3028         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3030     For i = 0 To 2
3031         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3038     first = LBound(matrix)
3039     For j = 0 To 2
3040         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3042     For i = 0 To 2
3043         For j = 0 To 2
3044             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3047     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3051     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3059     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3064     For i = 0 To 2
3065         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3067     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3073     stored = record(key)
3074     If convert = 0 Then
3075         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3077         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
3088     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
3090     matrix = view.ModelToViewTransform.ArrayData
3091     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
3093     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3094     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3095     Set found = New Collection
3096     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3098         Set curve = entity.GetCurve()
3099         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3101             If curve.IsLine() Then
3102                 Set record = CreateObject("Scripting.Dictionary")
3103                 record("kind") = "line"
3104                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3106                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3108                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3110                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3113                 parameters = curve.CircleParams
3114                 Set record = CreateObject("Scripting.Dictionary")
3115                 record("kind") = "circle"
3116                 Set record("entity") = entity
3117                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3119                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3124     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3125     chosen = -1
3126     For convert = 0 To 1
3127         ok = True
3128         For Each record In found
3129             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3130             If record("kind") = "line" Then
3131                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3134         If ok Then
3135             chosen = convert
3136             Exit For
        End If
    Next convert
3139     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3140     spaceName = IIf(chosen = 0, "model", "view")
3141     For Each record In found
3142         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3143         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3145     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3151     For Each record In records
3152         If record("kind") = "line" Then
3153             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3154                 Set PlanSingle = record
3155                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3164     For Each record In records
3165         If record("kind") = "circle" Then
3166             If NearFlat(record("a"), point) Then
3167                 Set PlanReference = record
3168                 Exit Function
            End If
        End If
    Next record
3172     For Each record In records
3173         If record("kind") = "line" Then
3174             a = record("a")
3175             b = record("b")
3176             runX = b(0) - a(0)
3177             runY = b(1) - a(1)
3178             size = Sqr(runX * runX + runY * runY)
3179             If size > 0.000000001 Then
3180                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3181                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3182                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3183                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3184                         Set PlanReference = record
3185                         Exit Function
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
3197     dx = second(0) - first(0)
3198     dy = second(1) - first(1)
3199     length = Sqr(dx * dx + dy * dy)
3200     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3201     Set lineRecord = PlanSingle(records, first, second)
3202     If Not lineRecord Is Nothing Then
3203         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3205         DimensionPlan.Add lineRecord
3206         Exit Function
    End If
3208     Set one = PlanReference(records, first, dx / length, dy / length)
3209     Set two = PlanReference(records, second, dx / length, dy / length)
3210     If one Is Nothing Or two Is Nothing Then Exit Function
3211     If one Is two Then Exit Function
3212     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3214     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3216     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3220     On Error GoTo Failed
3221     Pick entity, appendSelection, 0
3222     TryPick = True
3223     Exit Function
Failed:
3225     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3232     doc.ClearSelection2 True
3233     If source Is Nothing Then
3234         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3236         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3239         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3241         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3243         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3245     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3247     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3249     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3250         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3252         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3254         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3256         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3257         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3259     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3265     For Each record In plan
3266         If Len(kinds) > 0 Then kinds = kinds & "+"
3267         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3270     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3272     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3274     doc.ClearSelection2 True
3275     Set pickView = view
3276     i = 0
3277     For Each record In plan
3278         If Not TryPick(record("entity"), i > 0) Then
3279             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3281             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3282             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3284         i = i + 1
    Next record
3286     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3288     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3290     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3292     Set display = doc.AddDimension2(textX, textY, 0#)
3293     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3295     Set dimensionValue = display.GetDimension2(0)
3296     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3298     measured = dimensionValue.SystemValue / 0.001
3299     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3301     doc.ClearSelection2 True
3302     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3308     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3310     Set view = drawingInterface.GetFirstView()
3311     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3313         Set display = view.GetFirstDisplayDimension5()
3314         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3316             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3317             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3319             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3321             If seen.Exists(key) Then
3322                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3325                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3328             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3331         Set view = view.GetNextView()
    Loop
3333     For i = LBound(expected) To UBound(expected)
3334         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3336         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3337         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3339             seen.Remove key
        Else
3341             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3345     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3346     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3357     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3359     Set sheetObject = drawingInterface.GetCurrentSheet()
3360     Require sheetObject, "The new drawing has no current sheet"
3361     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3363     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3364     labels = Array("base", "vertical", "beside")
3365     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3366     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3367     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3368     For k = 0 To 2
3369         Set activeView = views(k)
3370         axes(k) = ViewDrop(activeView)
3371         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3373         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3375     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3376     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3377     ReDim expected(UBound(dims))
3378     For index = 0 To UBound(dims)
3379         dimensionItem = dims(index)
3380         expected(index) = CDbl(dimensionItem(0))
3381         chosenView = -1
3382         For k = 0 To 2
3383             If Not cacheDone(k) Then
3384                 Set activeView = views(k)
3385                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3386                 cacheDone(k) = True
            End If
3388             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3389             If Not plan Is Nothing Then
3390                 chosenView = k
3391                 Exit For
            End If
        Next k
3394         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3395         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3397         outline = activeView.GetOutline()
3398         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3399         text = ""
    stepLabel = currentIdentity & ": Count"
3401         For k = 0 To plan.Count - 1
3402             If k > 0 Then text = text & " + "
3403             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3406         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3408     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3415     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3417     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3418     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3420     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3421     If Err.Number = 0 Then SaveFile path
3422     failureNumber = Err.Number
3423     failure = Err.Description
3424     failingStep = stepLabel
3425     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3427     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3428     stepLabel = failingStep
3429     On Error GoTo 0
3430     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3431     stepLabel = currentIdentity & ": DXF file check"
3432     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3434     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3436     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3438     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3443     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3444     Set BreakCornerFeature = NewestFeature()
3445     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3447     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3453     Set FoldedFlatPattern = FindFeature("FlatPattern")
3454     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3456     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3457     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3458     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3470     along = distance: across = distance * Tan(angle)
3471     If wantFlipped Then
3472         wanted = across: other = along
    Else
3474         wanted = along: other = across
    End If
3476     flipBit = wantFlipped
3477     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3479         doc.ClearSelection2 True
3480         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3481         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3483         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3484         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3485         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3487         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3488         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3489         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3490         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3491         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3493         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3495         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3497         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3498         flipBit = Not flipBit
    Next attempt
3500     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3501     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3508     RecordMitigation "fillet3-variable-doc-example", True, True
3509     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3511     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3513         doc.ClearSelection2 True
3514         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3517     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3518     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3529     RecordMitigation "fillet-variable-featuredata", True, True
3530     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3531     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3532     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3534     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3536     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3537     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3539     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3540     Set edgeArray(0) = edge
3541     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3543     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3545     count = filletData.FilletItemsCount
3546     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3548         RecordMitigation "fillet-variable-access-selections", True, True
3549         firstCount = count
3550         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3551         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3553         accessed = filletData.AccessSelections(doc, Nothing)
3554         failureNumber = Err.Number
3555         failure = Err.Description
3556         Err.Clear
3557         On Error GoTo 0
3558         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3562             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3563             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3565         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3567         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3569         count = filletData.FilletItemsCount
3570         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3572             If accessed Then filletData.ReleaseSelectionAccess
3573             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3575         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3578     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3580     Set ends(1) = edge.GetEndVertex()
3581     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3583         Set filletItem = filletData.GetFilletItemAtIndex(index)
3584         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3585         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3587         point = filletItem.GetPoint()
3588         failure = Err.Description
3589         If Err.Number <> 0 Then point = Empty
3590         Err.Clear
3591         On Error GoTo 0
3592         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3593         matched = -1
3594         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3596             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3598         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3599         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3600         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3602         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3605     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3607     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3608     If VariableFilletFeatureData Is Nothing Then
3609         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3611         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3617     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3622     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3623     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3629     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3631     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3632     If Err.Number <> 0 Then
3633         Err.Clear
3634         SelectionDetail = "sel=?"
3635         Exit Function
    End If
3637     For i = 1 To total
3638         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3640         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3649         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3651         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3653     Err.Clear
3654     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3660     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3662     point = vertex.GetPoint()
3663     If Err.Number <> 0 Or Not IsArray(point) Then
3664         Err.Clear
3665         VertexText = "?"
3666         Exit Function
    End If
3668     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3674     ItemKind = "?"
3675     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3677     found = target.GetPoint()
3678     If Err.Number = 0 Then
3679         ItemKind = "V"
3680         Exit Function
    End If
3682     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3684     Set found = target.GetCurve()
3685     If Err.Number = 0 Then ItemKind = "E"
3686     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3692     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3694     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3695     If Err.Number <> 0 Or filletData Is Nothing Then
3696         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3697         Err.Clear
3698         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3701     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3703     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3705     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3707     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3708     Set edgeArray(0) = edge
3709     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3711     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3713     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3715     Set item = filletData.GetFilletItemAtIndex(0)
3716     If item Is Nothing Then
3717         text = text & " item0=none"
    Else
3719         text = text & " item0=" & ItemKind(item)
    End If
3721     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3722     Err.Clear
3723     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
3728     If Len(steps) > 0 Then steps = steps & " "
3729     If Err.Number <> 0 Then
3730         steps = steps & label & "=ERR"
    Else
3732         steps = steps & label & "=ok"
    End If
3734     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
3743     On Error Resume Next
3744     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3746     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
3747     If Err.Number <> 0 Or varFilletData Is Nothing Then
3748         NoteAdd "def=none " & Left$(Err.Description, 40)
3749         Err.Clear
3750         Exit Function
    End If
3752     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
3754     count = varFilletData.FilletEdgeCount
3755     steps = "ne=" & CStr(count)
3756     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
3758     varFilletData.DefaultRadius = startRadius
3759     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
3761     varFilletData.SetRadius vertex0, startRadius
3762     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
3764     varFilletData.SetRadius vertex1, endRadius
3765     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
3767     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
3769     radius1 = varFilletData.GetRadius(vertex1) * 1000#
3770     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
3771     Err.Clear
3772     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3774     Set created = doc.FeatureManager.CreateFeature(varFilletData)
3775     If Err.Number <> 0 Then
3776         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
3777         Err.Clear
3778         Exit Function
    End If
3780     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
3786     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3788     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3790     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3792     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
3793     If Err.Number <> 0 Then
3794         FilletControlPoint = "ERR"
    Else
3796         FilletControlPoint = YesNo(picked)
    End If
3798     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
3808     chosen = probeCandidate
3809     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3810     middle = (startRadius + endRadius) / 2#
3811     options = 1 Or 4 Or 64 Or 128
3812     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3813     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3815     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3817     Set vertices(1) = edge.GetEndVertex()
3818     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3819     beforeName = NewestName()
3820     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
3822     doc.ClearSelection2 True
3823     Pick edge, False, 1
3824     If chosen = "createfeature-varfillet-data" Then
3825         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
3827         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
3828         NoteAdd "before call " & SelectionDetail()
3829         pairZero(0) = 0#: pairZero(1) = 0#
3830         zeroPair = pairZero
3831         oneZero(0) = 0#
3832         zeroOne = oneZero
3833         onePoint(0) = middle
3834         pointRadius = onePoint
3835         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
3838                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
3841                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
3844                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
3846                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
3849     If Not feature Is Nothing Then returnText = "feature"
3850     NoteAdd "ret=" & returnText
3851     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3853         Set newest = NewestFeature()
3854         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3856             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3858                 NoteAdd "newest=" & newest.Name
3859                 Set feature = newest
            End If
        End If
    End If
3863     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3867     If value Then
3868         YesNo = "True"
    Else
3870         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3879     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3881     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3883     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3884     If selected Or after = before + 1 Then
3885         If Not selected Then
3886             RecordMitigation "feature-select2-false-but-selected", True, True
3887             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3889         Exit Sub
    End If
3891     If Len(byNameType) > 0 Then
3892         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3894         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3896         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3897             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3898             Exit Sub
        End If
    End If
3901     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3907     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3908     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3910         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3912         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3914         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3915         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3916         If grew = 1 Then
3917             If i > 0 Then
3918                 RecordMitigation "start-point-select-type", True, True
3919                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3921             SelectStartPoint = CStr(kinds(i))
3922             Exit Function
        End If
    Next i
3925     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3931     If candidate Is Nothing Then
3932         Set made = NewestFeature()
    Else
3934         Set made = candidate
    End If
3936     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3938     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3940     shown = made.Name
3941     For Each piece In Split(LCase$(wanted), "|")
3942         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3944     If shown = beforeName Or Not found Then
3945         stepLabel = currentIdentity & ": " & apiName
3946         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3948     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3953     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3955     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3959     If returned Then Exit Sub
3960     RecordMitigation "variable-helix-call-returned-false", False, True
3961     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3969     Set helixData = helix.GetDefinition()
3970     If helixData Is Nothing Then
3971         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3972         Exit Sub
    End If
3974     pitchCount = "n/a"
3975     If wantVariable Then
3976         pitchCount = "unreadable"
3977         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3979         pitchCount = CStr(helixData.PitchCount)
3980         If Err.Number <> 0 Then pitchCount = "unreadable"
3981         Err.Clear
3982         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3985     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3987     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3992     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3993     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3995         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3997     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3999         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
4001     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
4003         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
4005     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
4006     If wantVariable And IsNumeric(pitchCount) Then
4007         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
4009     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
4016     doc.ClearSelection2 True
4017     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
4018     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
4020     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
4021     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
4022     HelixReadBack made, expected, label, False, 0
4023     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
4032     chosen = probeCandidate
4033     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
4034     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
4036     doc.ClearSelection2 True
4037     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4039         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4041         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
4043         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
4045     beforeName = NewestName()
4046     probeNote = ""
4047     NoteAdd chosen & ": Helixdef " & CStr(defined)
4048     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
4049     If Len(returns) > 0 Then returns = returns & " "
4050     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
4051     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
4053         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
4055         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
4057     For i = 1 To (UBound(regions) + 1) \ 3 - 1
4058         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
4059         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
4061     NoteAdd returns
4062     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
4063     editing = "?"
4064     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4066     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
4067     Err.Clear
4068     On Error GoTo 0
4069     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
4071     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
4072     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
4073     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
4074     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
4075     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
4080     If failed Then
4081         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
4083         HelixReturnText = "-"
    ElseIf CBool(returned) Then
4085         HelixReturnText = "T"
    Else
4087         HelixReturnText = "F"
4088         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
4094     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
4096     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
4097     failed = (Err.Number <> 0)
4098     Err.Clear
4099     On Error GoTo 0
4100     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4105     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4107     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4108     failed = (Err.Number <> 0)
4109     Err.Clear
4110     On Error GoTo 0
4111     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4116     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4118     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4119     failed = (Err.Number <> 0)
4120     Err.Clear
4121     On Error GoTo 0
4122     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4127     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4129     returned = doc.ForceRebuild3(True)
4130     failed = (Err.Number <> 0)
4131     Err.Clear
4132     On Error GoTo 0
4133     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4138     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4147     Set reference = curveFeature.GetSpecificFeature2()
4148     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4150     Set firstEdge = reference.GetFirstSegment()
4151     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4153     Set curveObject = firstEdge.GetCurve()
4154     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4156     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4158     values = curveObject.Evaluate2(startParameter, 1)
4159     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4160     first = LBound(values)
4161     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4162     For i = 0 To 2
4163         helixStart(i) = CDbl(values(first + i))
4164         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4166     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4167     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4168     For i = 0 To 2
4169         helixTangent(i) = helixTangent(i) / length
    Next i
4171     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4178     Set reference = curveFeature.GetSpecificFeature2()
4179     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4181     Set edge = reference.GetFirstSegment()
4182     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4183     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4185         count = reference.GetSegmentCount()
4186         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4188             Set edge = reference.GetNextSegment()
4189             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4192     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4199     helixEndKnown = False
4200     On Error GoTo Unavailable
4201     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4203     Set curveObject = lastEdge.GetCurve()
4204     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4206     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4208     values = curveObject.Evaluate2(endParameter, 1)
4209     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4210     first = LBound(values)
4211     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4212     For i = 0 To 2
4213         helixEnd(i) = CDbl(values(first + i))
4214         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4216     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4217     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4218     For i = 0 To 2
4219         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4221     helixEndKnown = True
4222     Exit Sub
Unavailable:
4224     helixEndKnown = False
4225     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4232     Set edge = CurveEdge(curveFeature, wantEnd)
4233     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4235         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4238         Set vertex = edge.GetStartVertex()
    End If
4240     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4242     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4244     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4246     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4248     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4250     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4251     If wantEnd Then
4252         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4254         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4262     If PlaneHas("path-by-name") Then
4263         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4265         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4268     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4269     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4271         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4273         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4274         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4277         Set reference = curveFeature.GetSpecificFeature2()
4278         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4280         count = reference.GetSegmentCount()
4281         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4283         Set edge = reference.GetFirstSegment()
4284         For i = 1 To count
4285             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4287             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4289             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4291             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4293             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4296         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4297         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4299         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4308     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4310         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4312     SelectSweepPath curveFeature
4313     If PlaneHas("circular-profile") Then
4314         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4316         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4319         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4320         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4322         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4324         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4326         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4328         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4330         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4332         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4335         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4337     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4338         DiagEndFaces
4339         NoteProbe
    End If
4341     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4347     baseName = itemName
4348     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4349     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4354     PlaneBase = ""
4355     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4356     PlaneBase = probeCandidate
4357     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4362     PlaneHas = False
4363     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4368     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4373     For i = LBound(values) To UBound(values)
4374         If i > LBound(values) Then text = text & ","
4375         text = text & NoteNumber(CDbl(values(i)))
    Next i
4377     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4383     first = LBound(matrix)
4384     scaleFactor = CDbl(matrix(first + 12))
4385     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4386     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4387     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4388     For i = 0 To 2
4389         For j = 0 To 2
4390             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4393     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4397     diagLengthKnown = False
4398     diagLength = 0#
4399     diagEdges = 0
4400     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4401     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4409     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4410     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4411     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4412     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4413     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4414     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4415     text = text & " pierce=" & diagPierceText
4416     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4423     diagLengthKnown = False
4424     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4426     Set reference = curveFeature.GetSpecificFeature2()
4427     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4429     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4431     Set edge = reference.GetFirstSegment()
4432     For i = 1 To edgeCount
4433         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4435         Set curve = edge.GetCurve()
4436         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4438         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4440         total = total + curve.GetLength3(lowParameter, highParameter)
4441         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4443         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4445     diagLength = total * 1000#
4446     diagEdges = edgeCount
4447     diagLengthKnown = True
4448     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4450     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4457     diagCentreText = ""
4458     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4460     Set centrePoint = circleSegment.GetCenterPoint2()
4461     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4463     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4465     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4467     sz = centrePoint.Z
4468     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4470     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4471     If Err.Number <> 0 Then GoTo Finish
4472     If Not MatrixUsable(matrix) Then GoTo Finish
4473     model = MatrixInversePoint(matrix, sx, sy, sz)
4474     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4475     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4477     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4483     diagFacesText = ""
4484     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4486     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4487     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4488     For i = LBound(bodies) To UBound(bodies)
4489         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4491         faces = body.GetFaces()
4492         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4493         For j = LBound(faces) To UBound(faces)
4494             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4496             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4498                 box = face.GetBox()
4499                 If Err.Number = 0 And IsArray(box) Then
4500                     first = LBound(box)
4501                     count = count + 1
4502                     If count <= 3 Then
4503                         If Len(text) > 0 Then text = text & ";"
4504                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4507                 Err.Clear
            End If
4509             Err.Clear
        Next j
    Next i
4512     diagFacesText = text
4513     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4515     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4520     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4527     doc.SketchManager.Insert3DSketch True
4528     callInputs = "coordinates(m)=" & NumberList(Array(x, y, z))
4529     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4531     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4532     EndEntity
4533     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4535     doc.SketchManager.Insert3DSketch True
4536     Set sketchFeature = NewestFeature()
4537     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4539     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4541     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4543     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4545     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4553     DiagReset
4554     CurveStart curveFeature
4555     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4556     note = ""
4557     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4558     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4560     CurveEnd curveFeature
4561     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4562     DiagCurveLength curveFeature
4563     chosen = PlaneBase()
4564     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4566     doc.ClearSelection2 True
4567     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4568     first = swRefPlaneReferenceConstraint_Perpendicular
4569     second = swRefPlaneReferenceConstraint_Coincident
4570     If chosen = "origin-on-curve" Then
4571         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4572         second = 0
4573         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4575         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4577         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4579         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4581     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4582     NoteProbe
4583     summary = SelectionSummary()
4584     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4586     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4587     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4588     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4593     If helixStartKnown Then
4594         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4596         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4604     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4606     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4607     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4608     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4609     first = LBound(matrix)
4610     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4611     If dotValue > 1# Then dotValue = 1#
4612     If dotValue < 0.000000000001 Then
4613         angle = 1.5707963267949
    Else
4615         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4617     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4619     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4620     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4621     NoteProbe
4622     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4625         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4626         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4627         If dotValue > 1# Then dotValue = 1#
4628         If dotValue < 0.000000000001 Then
4629             farAngle = 1.5707963267949
        Else
4631             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4633         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4635         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4636             RecordMitigation "profile-plane-through-curve-end", True, True
4637             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4638             For i = 0 To 2
4639                 helixStart(i) = helixEnd(i)
4640                 helixTangent(i) = helixEndTangent(i)
            Next i
4642             localValues = farValues
4643             angle = farAngle
4644             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4647     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4648     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4654     doc.ClearSelection2 True
4655     sketchPlane = "on_plane"
4656     Require planeFeature, "Profile plane was not built"
4657     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4659     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4661     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4666     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4667     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4668     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4675     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4677         diagPierceText = "off"
4678         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4679         Exit Sub
    End If
4681     diagPierceText = "on"
4682     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4684     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4686     Set centrePoint = circleSegment.GetCenterPoint2()
4687     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4689     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4691     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4693     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4695     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4697     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4698     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4700     doc.SketchAddConstraints "sgATPIERCE"
4701     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4702     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4704     doc.ClearSelection2 True
4705     Exit Sub
Skipped:
4707     reason = Err.Description
4708     On Error Resume Next
4709     RecordMitigation "pierce-relation-skipped", True, True
4710     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4711     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4713     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4717     Select Case index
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
        Case 98: DesignId = "W01a"
        Case 99: DesignId = "W01b"
        Case 100: DesignId = "W01c"
        Case 101: DesignId = "W01d"
        Case 102: DesignId = "W01e"
        Case 103: DesignId = "W01f"
        Case 104: DesignId = "W01g"
        Case 105: DesignId = "W01h"
        Case 106: DesignId = "D04a"
        Case 107: DesignId = "D05a"
    End Select
End Function

Private Function Unsupported(ByVal index As Long) As String
4830     Select Case index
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
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
4943     Select Case index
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
4955     Select Case index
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
    End Select
End Sub

Private Sub VerifyDesign(ByVal index As Long)
5068     checkFailures = ""
5069     checkReport = ""
5070     Select Case index
        Case 0
5072             ExpectVolume 6000.0#
5073             ExpectBound 0, -1, -10.0#
5074             ExpectBound 1, -1, -15.0#
5075             ExpectBound 2, -1, 0.0#
5076             ExpectBound 0, 1, 10.0#
5077             ExpectBound 1, 1, 15.0#
5078             ExpectBound 2, 1, 10.0#
        Case 1
5080             ExpectVolume 7200.0#
5081             ExpectBound 0, -1, -10.0#
5082             ExpectBound 1, -1, -15.0#
5083             ExpectBound 2, -1, 0.0#
5084             ExpectBound 0, 1, 10.0#
5085             ExpectBound 1, 1, 15.0#
5086             ExpectBound 2, 1, 12.0#
        Case 2
5088             ExpectVolume 62831.85#
5089             ExpectBound 0, -1, -30.0#
5090             ExpectBound 1, -1, -30.0#
5091             ExpectBound 2, -1, 0.0#
5092             ExpectBound 0, 1, 30.0#
5093             ExpectBound 1, 1, 30.0#
5094             ExpectBound 2, 1, 40.0#
        Case 3
5096             ExpectVolume 47123.89#
5097             ExpectBound 2, -1, 0.0#
5098             ExpectBound 2, 1, 40.0#
        Case 4
5100             ExpectVolume 5803.65#
5101             ExpectBound 0, -1, -10.0#
5102             ExpectBound 1, -1, -15.0#
5103             ExpectBound 2, -1, 0.0#
5104             ExpectBound 0, 1, 10.0#
5105             ExpectBound 1, 1, 15.0#
5106             ExpectBound 2, 1, 10.0#
        Case 5
5108             ExpectVolume 5671.7#
5109             ExpectBound 0, -1, -10.0#
5110             ExpectBound 1, -1, -15.0#
5111             ExpectBound 2, -1, 0.0#
5112             ExpectBound 0, 1, 10.0#
5113             ExpectBound 1, 1, 15.0#
5114             ExpectBound 2, 1, 10.0#
        Case 6
5116             ExpectVolume 5991.42#
5117             ExpectBound 0, -1, -10.0#
5118             ExpectBound 1, -1, -15.0#
5119             ExpectBound 2, -1, 0.0#
5120             ExpectBound 0, 1, 10.0#
5121             ExpectBound 1, 1, 15.0#
5122             ExpectBound 2, 1, 10.0#
        Case 7
5124             ExpectVolume 5980.69#
5125             ExpectBound 0, -1, -10.0#
5126             ExpectBound 1, -1, -15.0#
5127             ExpectBound 2, -1, 0.0#
5128             ExpectBound 0, 1, 10.0#
5129             ExpectBound 1, 1, 15.0#
5130             ExpectBound 2, 1, 10.0#
        Case 8
5132             ExpectVolume 5982.83#
5133             ExpectBound 0, -1, -10.0#
5134             ExpectBound 1, -1, -15.0#
5135             ExpectBound 2, -1, 0.0#
5136             ExpectBound 0, 1, 10.0#
5137             ExpectBound 1, 1, 15.0#
5138             ExpectBound 2, 1, 10.0#
        Case 9
5140             ExpectBound 0, -1, -10.0#
5141             ExpectBound 1, -1, -15.0#
5142             ExpectBound 2, -1, 0.0#
5143             ExpectBound 0, 1, 10.0#
5144             ExpectBound 1, 1, 15.0#
5145             ExpectBound 2, 1, 10.0#
        Case 10
5147             ExpectBound 0, -1, -10.0#
5148             ExpectBound 1, -1, -15.0#
5149             ExpectBound 2, -1, 0.0#
5150             ExpectBound 0, 1, 10.0#
5151             ExpectBound 1, 1, 15.0#
5152             ExpectBound 2, 1, 10.0#
        Case 11
5154             ExpectVolume 5990.0#
5155             ExpectBound 0, -1, -10.0#
5156             ExpectBound 1, -1, -15.0#
5157             ExpectBound 2, -1, 0.0#
5158             ExpectBound 0, 1, 10.0#
5159             ExpectBound 1, 1, 15.0#
5160             ExpectBound 2, 1, 10.0#
        Case 12
5162             ExpectVolume 5977.5#
5163             ExpectBound 0, -1, -10.0#
5164             ExpectBound 1, -1, -15.0#
5165             ExpectBound 2, -1, 0.0#
5166             ExpectBound 0, 1, 10.0#
5167             ExpectBound 1, 1, 15.0#
5168             ExpectBound 2, 1, 10.0#
        Case 13
5170             ExpectVolume 5980.0#
5171             ExpectBound 0, -1, -10.0#
5172             ExpectBound 1, -1, -15.0#
5173             ExpectBound 2, -1, 0.0#
5174             ExpectBound 0, 1, 10.0#
5175             ExpectBound 1, 1, 15.0#
5176             ExpectBound 2, 1, 10.0#
        Case 14
5178             ExpectVolume 5980.0#
5179             ExpectBound 0, -1, -10.0#
5180             ExpectBound 1, -1, -15.0#
5181             ExpectBound 2, -1, 0.0#
5182             ExpectBound 0, 1, 10.0#
5183             ExpectBound 1, 1, 15.0#
5184             ExpectBound 2, 1, 10.0#
        Case 15
5186             ExpectVolume 5976.91#
5187             ExpectBound 0, -1, -10.0#
5188             ExpectBound 1, -1, -15.0#
5189             ExpectBound 2, -1, 0.0#
5190             ExpectBound 0, 1, 10.0#
5191             ExpectBound 1, 1, 15.0#
5192             ExpectBound 2, 1, 10.0#
        Case 16
5194             ExpectVolume 5976.91#
5195             ExpectBound 0, -1, -10.0#
5196             ExpectBound 1, -1, -15.0#
5197             ExpectBound 2, -1, 0.0#
5198             ExpectBound 0, 1, 10.0#
5199             ExpectBound 1, 1, 15.0#
5200             ExpectBound 2, 1, 10.0#
        Case 17
5202             ExpectVolume 2098.5#
5203             ExpectBound 0, -1, -10.0#
5204             ExpectBound 1, -1, -15.0#
5205             ExpectBound 2, -1, 0.0#
5206             ExpectBound 0, 1, 10.0#
5207             ExpectBound 1, 1, 15.0#
5208             ExpectBound 2, 1, 10.0#
        Case 18
5210             ExpectVolume 2672.0#
5211             ExpectBound 0, -1, -10.0#
5212             ExpectBound 1, -1, -15.0#
5213             ExpectBound 2, -1, 0.0#
5214             ExpectBound 0, 1, 10.0#
5215             ExpectBound 1, 1, 15.0#
5216             ExpectBound 2, 1, 10.0#
        Case 19
5218             ExpectVolume 11623.01#
5219             ExpectBound 0, -1, 0.0#
5220             ExpectBound 1, -1, 0.0#
5221             ExpectBound 2, -1, 0.0#
5222             ExpectBound 0, 1, 60.0#
5223             ExpectBound 1, 1, 40.0#
5224             ExpectBound 2, 1, 5.0#
        Case 20
5226             ExpectVolume 11497.35#
5227             ExpectBound 0, -1, 0.0#
5228             ExpectBound 1, -1, 0.0#
5229             ExpectBound 2, -1, 0.0#
5230             ExpectBound 0, 1, 60.0#
5231             ExpectBound 1, 1, 40.0#
5232             ExpectBound 2, 1, 5.0#
        Case 21
5234             ExpectVolume 13288.94#
5235             ExpectBound 0, -1, -30.0#
5236             ExpectBound 1, -1, -30.0#
5237             ExpectBound 2, -1, 0.0#
5238             ExpectBound 0, 1, 30.0#
5239             ExpectBound 1, 1, 30.0#
5240             ExpectBound 2, 1, 5.0#
        Case 22
5242             ExpectVolume 13006.19#
5243             ExpectBound 0, -1, -30.0#
5244             ExpectBound 1, -1, -30.0#
5245             ExpectBound 2, -1, 0.0#
5246             ExpectBound 0, 1, 30.0#
5247             ExpectBound 1, 1, 30.0#
5248             ExpectBound 2, 1, 5.0#
        Case 23
5250             ExpectVolume 6250.0#
5251             ExpectBound 0, -1, -10.0#
5252             ExpectBound 1, -1, -20.0#
5253             ExpectBound 2, -1, 0.0#
5254             ExpectBound 0, 1, 10.0#
5255             ExpectBound 1, 1, 20.0#
5256             ExpectBound 2, 1, 10.0#
        Case 24
5258             ExpectVolume 6300.0#
5259             ExpectBound 0, -1, -10.0#
5260             ExpectBound 1, -1, -20.0#
5261             ExpectBound 2, -1, 0.0#
5262             ExpectBound 0, 1, 10.0#
5263             ExpectBound 1, 1, 20.0#
5264             ExpectBound 2, 1, 10.0#
        Case 25
5266             ExpectVolume 825.71#
        Case 26
5268             ExpectVolume 1290.17#
        Case 27
5270             ExpectBound 0, -1, -10.0#
5271             ExpectBound 1, -1, -10.0#
5272             ExpectBound 2, -1, 0.0#
5273             ExpectBound 0, 1, 10.0#
5274             ExpectBound 1, 1, 10.0#
5275             ExpectBound 2, 1, 30.0#
        Case 28
5277             ExpectBound 0, -1, -10.0#
5278             ExpectBound 1, -1, -10.0#
5279             ExpectBound 2, -1, 0.0#
5280             ExpectBound 0, 1, 10.0#
5281             ExpectBound 1, 1, 10.0#
5282             ExpectBound 2, 1, 40.0#
        Case 29
5284             ExpectVolume 6000.0#
5285             ExpectSize 0, 20.0#
5286             ExpectSize 1, 30.0#
5287             ExpectSize 2, 10.0#
        Case 30
5289             ExpectVolume 9375.0#
5290             ExpectSize 0, 25.0#
5291             ExpectSize 1, 30.0#
5292             ExpectSize 2, 12.5#
        Case 31
5294             ExpectVolume 392.7#
5295             ExpectBound 0, -1, -5.0#
5296             ExpectBound 1, -1, -5.0#
5297             ExpectBound 2, -1, 15.0#
5298             ExpectBound 0, 1, 5.0#
5299             ExpectBound 1, 1, 5.0#
5300             ExpectBound 2, 1, 20.0#
        Case 32
5302             ExpectVolume 392.7#
5303             ExpectBound 0, -1, -5.0#
5304             ExpectBound 1, -1, -5.0#
5305             ExpectBound 2, -1, 20.0#
5306             ExpectBound 0, 1, 5.0#
5307             ExpectBound 1, 1, 5.0#
5308             ExpectBound 2, 1, 25.0#
        Case 33
5310             ExpectVolume 299.43#
        Case 34
5312             ExpectVolume 318.09#
        Case 35
5314             ExpectVolume 6000.0#
5315             ExpectBound 0, -1, -10.0#
5316             ExpectBound 1, -1, -15.0#
5317             ExpectBound 2, -1, 0.0#
5318             ExpectBound 0, 1, 10.0#
5319             ExpectBound 1, 1, 15.0#
5320             ExpectBound 2, 1, 10.0#
        Case 36
5322             ExpectVolume 6000.0#
5323             ExpectBound 0, -1, -10.0#
5324             ExpectBound 1, -1, -15.0#
5325             ExpectBound 2, -1, 0.0#
5326             ExpectBound 0, 1, 10.0#
5327             ExpectBound 1, 1, 15.0#
5328             ExpectBound 2, 1, 10.0#
        Case 37
5330             ExpectVolume 392.7#
5331             ExpectSize 0, 5.0#
5332             ExpectSize 1, 5.0#
5333             ExpectSize 2, 20.0#
        Case 38
5335             ExpectVolume 12000.0#
5336             ExpectBound 0, -1, 0.0#
5337             ExpectBound 1, -1, 0.0#
5338             ExpectBound 2, -1, 0.0#
5339             ExpectBound 0, 1, 100.0#
5340             ExpectBound 1, 1, 60.0#
5341             ExpectBound 2, 1, 2.0#
5342             ExpectSheet "bend_radius", 1.0#
5343             ExpectSheet "k_factor", 0.44#
5344             ExpectSheet "thickness", 2.0#
        Case 39
5346             ExpectVolume 15000.0#
5347             ExpectBound 0, -1, 0.0#
5348             ExpectBound 1, -1, 0.0#
5349             ExpectBound 2, -1, 0.0#
5350             ExpectBound 0, 1, 100.0#
5351             ExpectBound 1, 1, 60.0#
5352             ExpectBound 2, 1, 2.5#
5353             ExpectSheet "bend_radius", 1.0#
5354             ExpectSheet "k_factor", 0.44#
5355             ExpectSheet "thickness", 2.5#
        Case 40
5357             ExpectVolume 15428.32#
5358             ExpectBound 0, -1, 0.0#
5359             ExpectBound 1, -1, 0.0#
5360             ExpectBound 2, -1, 0.0#
5361             ExpectBound 0, 1, 100.0#
5362             ExpectBound 2, 1, 20.0#
5363             ExpectSheet "bend_radius", 1.0#
5364             ExpectSheet "k_factor", 0.44#
5365             ExpectSheet "thickness", 2.0#
        Case 41
5367             ExpectVolume 16428.32#
5368             ExpectBound 0, -1, 0.0#
5369             ExpectBound 1, -1, 0.0#
5370             ExpectBound 2, -1, 0.0#
5371             ExpectBound 0, 1, 100.0#
5372             ExpectBound 2, 1, 25.0#
5373             ExpectSheet "bend_radius", 1.0#
5374             ExpectSheet "k_factor", 0.44#
5375             ExpectSheet "thickness", 2.0#
        Case 42
5377             ExpectSheet "bend_radius", 1.0#
5378             ExpectSheet "k_factor", 0.44#
5379             ExpectSheet "thickness", 2.0#
        Case 43
5381             ExpectSheet "bend_radius", 1.0#
5382             ExpectSheet "k_factor", 0.44#
5383             ExpectSheet "thickness", 2.0#
        Case 44
5385             ExpectSheet "bend_radius", 1.0#
5386             ExpectSheet "k_factor", 0.44#
5387             ExpectSheet "thickness", 2.0#
        Case 45
5389             ExpectBound 0, -1, 0.0#
5390             ExpectBound 1, -1, 0.0#
5391             ExpectBound 2, -1, 0.0#
5392             ExpectBound 0, 1, 100.0#
5393             ExpectBound 2, 1, 20.0#
5394             ExpectSheet "bend_radius", 1.0#
5395             ExpectSheet "k_factor", 0.44#
5396             ExpectSheet "thickness", 2.0#
        Case 46
5398             ExpectBound 0, -1, 0.0#
5399             ExpectBound 1, -1, 0.0#
5400             ExpectBound 2, -1, 0.0#
5401             ExpectBound 0, 1, 100.0#
5402             ExpectBound 2, 1, 20.0#
5403             ExpectSheet "bend_radius", 1.0#
5404             ExpectSheet "k_factor", 0.44#
5405             ExpectSheet "thickness", 2.0#
        Case 47
5407             ExpectVolume 15428.32#
5408             ExpectBound 0, -1, 0.0#
5409             ExpectBound 1, -1, 0.0#
5410             ExpectBound 2, -1, 0.0#
5411             ExpectBound 0, 1, 100.0#
5412             ExpectBound 2, 1, 20.0#
5413             ExpectSheet "bend_radius", 1.0#
5414             ExpectSheet "k_factor", 0.44#
5415             ExpectSheet "thickness", 2.0#
        Case 49
5417             ExpectVolume 15342.48#
5418             ExpectBound 0, -1, 0.0#
5419             ExpectBound 1, -1, 0.0#
5420             ExpectBound 2, -1, 0.0#
5421             ExpectBound 0, 1, 100.0#
5422             ExpectBound 2, 1, 20.0#
5423             ExpectSheet "bend_radius", 2.0#
5424             ExpectSheet "k_factor", 0.3#
5425             ExpectSheet "thickness", 2.0#
        Case 50
5427             ExpectBound 0, -1, 0.0#
5428             ExpectBound 1, -1, 0.0#
5429             ExpectBound 2, -1, 0.0#
5430             ExpectBound 2, 1, 20.0#
5431             ExpectSheet "bend_radius", 1.0#
5432             ExpectSheet "k_factor", 0.44#
5433             ExpectSheet "thickness", 2.0#
        Case 51
5435             ExpectBound 0, -1, 0.0#
5436             ExpectBound 1, -1, 0.0#
5437             ExpectBound 2, -1, 0.0#
5438             ExpectBound 2, 1, 20.0#
5439             ExpectSheet "bend_radius", 1.0#
5440             ExpectSheet "k_factor", 0.44#
5441             ExpectSheet "thickness", 2.0#
        Case 52
5443             ExpectBound 0, -1, 0.0#
5444             ExpectBound 1, -1, 0.0#
5445             ExpectBound 2, -1, 0.0#
5446             ExpectBound 2, 1, 20.0#
5447             ExpectSheet "bend_radius", 1.0#
5448             ExpectSheet "k_factor", 0.44#
5449             ExpectSheet "thickness", 2.0#
        Case 53
5451             ExpectBound 0, -1, 0.0#
5452             ExpectBound 1, -1, 0.0#
5453             ExpectBound 2, -1, 0.0#
5454             ExpectBound 2, 1, 20.0#
5455             ExpectSheet "bend_radius", 1.0#
5456             ExpectSheet "k_factor", 0.44#
5457             ExpectSheet "thickness", 2.0#
        Case 54
5459             ExpectBound 0, -1, 0.0#
5460             ExpectBound 1, -1, 0.0#
5461             ExpectBound 2, -1, 0.0#
5462             ExpectBound 2, 1, 20.0#
5463             ExpectSheet "bend_radius", 1.0#
5464             ExpectSheet "k_factor", 0.44#
5465             ExpectSheet "thickness", 2.0#
        Case 55
5467             ExpectBound 0, -1, 0.0#
5468             ExpectBound 1, -1, 0.0#
5469             ExpectBound 2, -1, 0.0#
5470             ExpectBound 2, 1, 20.0#
5471             ExpectSheet "bend_radius", 1.0#
5472             ExpectSheet "k_factor", 0.44#
5473             ExpectSheet "thickness", 2.0#
        Case 56
5475             ExpectVolume 16970.8#
5476             ExpectSheet "bend_radius", 1.0#
5477             ExpectSheet "k_factor", 0.44#
5478             ExpectSheet "thickness", 2.0#
        Case 57
5480             ExpectVolume 17027.88#
5481             ExpectSheet "bend_radius", 1.0#
5482             ExpectSheet "k_factor", 0.44#
5483             ExpectSheet "thickness", 2.0#
        Case 61
5485             ExpectVolume 16970.8#
5486             ExpectSheet "bend_radius", 1.0#
5487             ExpectSheet "k_factor", 0.44#
5488             ExpectSheet "thickness", 2.0#
        Case 62
5490             ExpectSheet "bend_radius", 1.0#
5491             ExpectSheet "k_factor", 0.44#
5492             ExpectSheet "thickness", 2.0#
        Case 63
5494             ExpectBound 0, -1, 0.0#
5495             ExpectBound 1, -1, 0.0#
5496             ExpectBound 2, -1, 0.0#
5497             ExpectBound 2, 1, 20.0#
5498             ExpectSheet "bend_radius", 1.0#
5499             ExpectSheet "k_factor", 0.44#
5500             ExpectSheet "thickness", 2.0#
        Case 64
5502             ExpectVolume 15428.32#
5503             ExpectSheet "bend_radius", 1.0#
5504             ExpectSheet "k_factor", 0.44#
5505             ExpectSheet "thickness", 2.0#
        Case 65
5507             ExpectVolume 15428.32#
5508             ExpectSheet "bend_radius", 1.0#
5509             ExpectSheet "k_factor", 0.44#
5510             ExpectSheet "thickness", 2.0#
        Case 66
5512             ExpectVolume 15428.32#
5513             ExpectSheet "bend_radius", 1.0#
5514             ExpectSheet "k_factor", 0.44#
5515             ExpectSheet "thickness", 2.0#
        Case 67
5517             ExpectVolume 15428.32#
5518             ExpectSheet "bend_radius", 1.0#
5519             ExpectSheet "k_factor", 0.44#
5520             ExpectSheet "thickness", 2.0#
        Case 68
5522             ExpectVolume 11996.14#
5523             ExpectBound 0, -1, 0.0#
5524             ExpectBound 1, -1, 0.0#
5525             ExpectBound 2, -1, 0.0#
5526             ExpectBound 0, 1, 100.0#
5527             ExpectBound 1, 1, 60.0#
5528             ExpectBound 2, 1, 2.0#
5529             ExpectSheet "bend_radius", 1.0#
5530             ExpectSheet "k_factor", 0.44#
5531             ExpectSheet "thickness", 2.0#
        Case 69
5533             ExpectVolume 11989.27#
5534             ExpectBound 0, -1, 0.0#
5535             ExpectBound 1, -1, 0.0#
5536             ExpectBound 2, -1, 0.0#
5537             ExpectBound 0, 1, 100.0#
5538             ExpectBound 1, 1, 60.0#
5539             ExpectBound 2, 1, 2.0#
5540             ExpectSheet "bend_radius", 1.0#
5541             ExpectSheet "k_factor", 0.44#
5542             ExpectSheet "thickness", 2.0#
        Case 70
5544             ExpectVolume 11984.55#
5545             ExpectBound 0, -1, 0.0#
5546             ExpectBound 1, -1, 0.0#
5547             ExpectBound 2, -1, 0.0#
5548             ExpectBound 0, 1, 100.0#
5549             ExpectBound 1, 1, 60.0#
5550             ExpectBound 2, 1, 2.0#
5551             ExpectSheet "bend_radius", 1.0#
5552             ExpectSheet "k_factor", 0.44#
5553             ExpectSheet "thickness", 2.0#
        Case 71
5555             ExpectVolume 11943.45#
5556             ExpectBound 0, -1, 0.0#
5557             ExpectBound 1, -1, 0.0#
5558             ExpectBound 2, -1, 0.0#
5559             ExpectBound 0, 1, 100.0#
5560             ExpectBound 1, 1, 60.0#
5561             ExpectBound 2, 1, 2.0#
5562             ExpectSheet "bend_radius", 1.0#
5563             ExpectSheet "k_factor", 0.44#
5564             ExpectSheet "thickness", 2.0#
        Case 72
5566             ExpectVolume 11830.35#
5567             ExpectBound 0, -1, 0.0#
5568             ExpectBound 1, -1, 0.0#
5569             ExpectBound 2, -1, 0.0#
5570             ExpectBound 0, 1, 100.0#
5571             ExpectBound 1, 1, 60.0#
5572             ExpectBound 2, 1, 2.0#
5573             ExpectSheet "bend_radius", 1.0#
5574             ExpectSheet "k_factor", 0.44#
5575             ExpectSheet "thickness", 2.0#
        Case 73
5577             ExpectVolume 11660.71#
5578             ExpectBound 0, -1, 0.0#
5579             ExpectBound 1, -1, 0.0#
5580             ExpectBound 2, -1, 0.0#
5581             ExpectBound 0, 1, 100.0#
5582             ExpectBound 1, 1, 60.0#
5583             ExpectBound 2, 1, 2.0#
5584             ExpectSheet "bend_radius", 1.0#
5585             ExpectSheet "k_factor", 0.44#
5586             ExpectSheet "thickness", 2.0#
        Case 74
5588             ExpectVolume 11660.71#
5589             ExpectBound 0, -1, 0.0#
5590             ExpectBound 1, -1, 0.0#
5591             ExpectBound 2, -1, 0.0#
5592             ExpectBound 0, 1, 100.0#
5593             ExpectBound 1, 1, 60.0#
5594             ExpectBound 2, 1, 2.0#
5595             ExpectSheet "bend_radius", 1.0#
5596             ExpectSheet "k_factor", 0.44#
5597             ExpectSheet "thickness", 2.0#
        Case 98
5599             ExpectVolume 791.888#
5600             ExpectBound 0, -1, -11.0#
5601             ExpectBound 1, -1, -0.997#
5602             ExpectBound 2, -1, -11.0#
5603             ExpectBound 0, 1, 11.0#
5604             ExpectBound 1, 1, 20.997#
5605             ExpectBound 2, 1, 11.0#
        Case 99
5607             ExpectVolume 791.888#
5608             ExpectBound 0, -1, -11.0#
5609             ExpectBound 1, -1, -20.997#
5610             ExpectBound 2, -1, -11.0#
5611             ExpectBound 0, 1, 11.0#
5612             ExpectBound 1, 1, 0.997#
5613             ExpectBound 2, 1, 11.0#
        Case 100
5615             ExpectVolume 791.888#
5616             ExpectBound 0, -1, -11.0#
5617             ExpectBound 1, -1, -0.997#
5618             ExpectBound 2, -1, -11.0#
5619             ExpectBound 0, 1, 11.0#
5620             ExpectBound 1, 1, 20.997#
5621             ExpectBound 2, 1, 11.0#
        Case 101
5623             ExpectVolume 791.888#
5624             ExpectBound 0, -1, -11.0#
5625             ExpectBound 1, -1, -0.997#
5626             ExpectBound 2, -1, -11.0#
5627             ExpectBound 0, 1, 11.0#
5628             ExpectBound 1, 1, 20.997#
5629             ExpectBound 2, 1, 11.0#
        Case 102
5631             ExpectVolume 791.888#
5632             ExpectBound 0, -1, -11.0#
5633             ExpectBound 1, -1, -0.997#
5634             ExpectBound 2, -1, -11.0#
5635             ExpectBound 0, 1, 11.0#
5636             ExpectBound 1, 1, 20.997#
5637             ExpectBound 2, 1, 11.0#
        Case 103
5639             ExpectVolume 1580.51#
5640             ExpectBound 1, -1, -1.0#
5641             ExpectBound 1, 1, 1.0#
5642             ExpectSize 0, 57.023#
5643             ExpectSize 1, 2.0#
5644             ExpectSize 2, 59.512#
        Case 104
5646             ExpectBound 1, -1, -0.997#
5647             ExpectBound 1, 1, 20.998#
5648             ExpectSize 0, 28.173#
5649             ExpectSize 1, 21.995#
5650             ExpectSize 2, 28.612#
        Case 105
5652             ExpectBound 0, -1, -11.0#
5653             ExpectBound 1, -1, -0.997#
5654             ExpectBound 2, -1, -11.0#
5655             ExpectBound 0, 1, 11.0#
5656             ExpectBound 2, 1, 11.0#
        Case 106
5658             ExpectVolume 9608.63#
5659             ExpectBound 0, -1, 0.0#
5660             ExpectBound 1, -1, 0.0#
5661             ExpectBound 2, -1, 0.0#
5662             ExpectBound 0, 1, 40.0#
5663             ExpectBound 1, 1, 30.0#
5664             ExpectBound 2, 1, 30.0#
    End Select
5666     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5670     Select Case index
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
        Case 98: CandidateCount = 9
        Case 99: CandidateCount = 9
        Case 100: CandidateCount = 9
        Case 101: CandidateCount = 9
        Case 102: CandidateCount = 9
        Case 103: CandidateCount = 9
        Case 104: CandidateCount = 9
        Case 105: CandidateCount = 3
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
5697     Select Case index
        Case 9
5699             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5700             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5701             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5702             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
5704             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5705             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5706             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5707             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 50
5709             If number = 1 Then CandidateName = "length-less-thickness"
5710             If number = 2 Then CandidateName = "profile-less-thickness"
5711             If number = 3 Then CandidateName = "offset-less-thickness"
5712             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5714             If number = 1 Then CandidateName = "length-less-thickness"
5715             If number = 2 Then CandidateName = "profile-less-thickness"
5716             If number = 3 Then CandidateName = "offset-less-thickness"
5717             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5719             If number = 1 Then CandidateName = "length-less-thickness"
5720             If number = 2 Then CandidateName = "profile-less-thickness"
5721             If number = 3 Then CandidateName = "offset-less-thickness"
5722             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5724             If number = 1 Then CandidateName = "length-less-thickness"
5725             If number = 2 Then CandidateName = "profile-less-thickness"
5726             If number = 3 Then CandidateName = "offset-less-thickness"
5727             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5729             If number = 1 Then CandidateName = "length-less-thickness"
5730             If number = 2 Then CandidateName = "profile-less-thickness"
5731             If number = 3 Then CandidateName = "offset-less-thickness"
5732             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5734             If number = 1 Then CandidateName = "length-less-thickness"
5735             If number = 2 Then CandidateName = "profile-less-thickness"
5736             If number = 3 Then CandidateName = "offset-less-thickness"
5737             If number = 4 Then CandidateName = "unchanged-length"
        Case 56
5739             If number = 1 Then CandidateName = "reverse-false"
5740             If number = 2 Then CandidateName = "reverse-true"
5741             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5742             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 57
5744             If number = 1 Then CandidateName = "reverse-false"
5745             If number = 2 Then CandidateName = "reverse-true"
5746             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5747             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5749             If number = 1 Then CandidateName = "reverse-false"
5750             If number = 2 Then CandidateName = "reverse-true"
5751             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5752             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5754             If number = 1 Then CandidateName = "reverse-false"
5755             If number = 2 Then CandidateName = "reverse-true"
5756             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5757             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 63
5759             If number = 1 Then CandidateName = "length-less-thickness"
5760             If number = 2 Then CandidateName = "profile-less-thickness"
5761             If number = 3 Then CandidateName = "offset-less-thickness"
5762             If number = 4 Then CandidateName = "unchanged-length"
        Case 87
5764             If number = 1 Then CandidateName = "edge-distance-align1"
5765             If number = 2 Then CandidateName = "edge-distance-align2"
5766             If number = 3 Then CandidateName = "face-distance-align1"
5767             If number = 4 Then CandidateName = "face-distance-align2"
5768             If number = 5 Then CandidateName = "face-distance-flip"
        Case 98
5770             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5771             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5772             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5773             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5774             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5775             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5776             If number = 7 Then CandidateName = "edge-start-vertex"
5777             If number = 8 Then CandidateName = "curve-start-vertex"
5778             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5780             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5781             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5782             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5783             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5784             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5785             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5786             If number = 7 Then CandidateName = "edge-start-vertex"
5787             If number = 8 Then CandidateName = "curve-start-vertex"
5788             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5790             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5791             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5792             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5793             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5794             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5795             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5796             If number = 7 Then CandidateName = "edge-start-vertex"
5797             If number = 8 Then CandidateName = "curve-start-vertex"
5798             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5800             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5801             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5802             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5803             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5804             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5805             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5806             If number = 7 Then CandidateName = "edge-start-vertex"
5807             If number = 8 Then CandidateName = "curve-start-vertex"
5808             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5810             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5811             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5812             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5813             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5814             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5815             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5816             If number = 7 Then CandidateName = "edge-start-vertex"
5817             If number = 8 Then CandidateName = "curve-start-vertex"
5818             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5820             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5821             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5822             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5823             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5824             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5825             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5826             If number = 7 Then CandidateName = "edge-start-vertex"
5827             If number = 8 Then CandidateName = "curve-start-vertex"
5828             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5830             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5831             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5832             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5833             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5834             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5835             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5836             If number = 7 Then CandidateName = "edge-start-vertex"
5837             If number = 8 Then CandidateName = "curve-start-vertex"
5838             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 105
5840             If number = 1 Then CandidateName = "segments-only-height-pitch"
5841             If number = 2 Then CandidateName = "first-pitch-before-insert"
5842             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5847     Select Case index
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
        Case 98: IsAssembly = False
        Case 99: IsAssembly = False
        Case 100: IsAssembly = False
        Case 101: IsAssembly = False
        Case 102: IsAssembly = False
        Case 103: IsAssembly = False
        Case 104: IsAssembly = False
        Case 105: IsAssembly = False
        Case 106: IsAssembly = False
        Case 107: IsAssembly = False
    End Select
End Function

Private Function IsDrawing(ByVal index As Long) As Boolean
5960     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5964     Select Case index
        Case 107: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5970     Select Case index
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
6047             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6048             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
6050             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6051             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
6053             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6054             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
6056             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6057             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
6059             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6060             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
6062             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6063             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
6065             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6066             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6068             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6069             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6071             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6072             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6074             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6075             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6077             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6078             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 86
6080             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6081             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6083             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6084             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6086             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6087             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6089             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6090             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 90
6092             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6093             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6095             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6096             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6098             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6099             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6101             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6102             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6104             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6105             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6107             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6108             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6110             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6111             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
6113             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6114             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 98
        Case 99
        Case 100
        Case 101
        Case 102
        Case 103
        Case 104
        Case 105
        Case 106
        Case 107
6125             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6130     Select Case index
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
        Case 107: DependencyIds = "D04a"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6163     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6166     doc.ClearSelection2 True
6167     StartSketch "XY", Nothing, 0.0#
6168     p = LocalPoint(0.0#, 0.0#, 0.0#)
6169     q = p
6170     p(0) = p(0) - 0.01#
6171     p(1) = p(1) - 0.015#
6172     q(0) = q(0) + 0.01#
6173     q(1) = q(1) + 0.015#
6174     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6175     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6177     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6178     EndEntity
6179     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6180     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6181     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6183     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6185     doc.SketchManager.InsertSketch True
6186     Set feature = NewestFeature()
6187     Remember "0", feature
6188     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6191     doc.ClearSelection2 True
6192     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6194     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6196     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6197     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6205     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6208     doc.ClearSelection2 True
6209     StartSketch "XY", Nothing, 0.0#
6210     p = LocalPoint(0.0#, 0.0#, 0.0#)
6211     q = p
6212     p(0) = p(0) - 0.01#
6213     p(1) = p(1) - 0.015#
6214     q(0) = q(0) + 0.01#
6215     q(1) = q(1) + 0.015#
6216     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6217     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6219     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6220     EndEntity
6221     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6222     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6223     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6225     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6227     doc.SketchManager.InsertSketch True
6228     Set feature = NewestFeature()
6229     Remember "0", feature
6230     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6233     doc.ClearSelection2 True
6234     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6236     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6238     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6239     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6248     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6251     doc.ClearSelection2 True
6252     StartSketch "XZ", Nothing, 0.0#
6253     p = LocalPoint(0.02#, 0.0#, 0.0#)
6254     q = LocalPoint(0.03#, 0.0#, 0.04#)
6255     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6256     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6258     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6259     EndEntity
6260     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6261     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6262     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6264     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6266     doc.SketchManager.InsertSketch True
6267     Set feature = NewestFeature()
6268     Remember "0", feature
6269     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6272     doc.ClearSelection2 True
6273     Set feature = Ref("last")
6274     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6278     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6280     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6282     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6283     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6292     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6295     doc.ClearSelection2 True
6296     StartSketch "XZ", Nothing, 0.0#
6297     p = LocalPoint(0.02#, 0.0#, 0.0#)
6298     q = LocalPoint(0.03#, 0.0#, 0.04#)
6299     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6300     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6302     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6303     EndEntity
6304     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6305     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6306     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6308     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6310     doc.SketchManager.InsertSketch True
6311     Set feature = NewestFeature()
6312     Remember "0", feature
6313     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6316     doc.ClearSelection2 True
6317     Set feature = Ref("last")
6318     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6322     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6324     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6326     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6327     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6336     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6339     doc.ClearSelection2 True
6340     StartSketch "XY", Nothing, 0.0#
6341     p = LocalPoint(0.0#, 0.0#, 0.0#)
6342     q = p
6343     p(0) = p(0) - 0.01#
6344     p(1) = p(1) - 0.015#
6345     q(0) = q(0) + 0.01#
6346     q(1) = q(1) + 0.015#
6347     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6348     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6350     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6351     EndEntity
6352     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6353     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6354     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6356     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6358     doc.SketchManager.InsertSketch True
6359     Set feature = NewestFeature()
6360     Remember "0", feature
6361     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6364     doc.ClearSelection2 True
6365     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6367     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6369     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6370     Remember "1", feature
6371     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6372     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6374     doc.ClearSelection2 True
6375     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6376     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6378     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6379     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6388     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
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
6399     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6400     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6402     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6403     EndEntity
6404     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6405     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6406     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6408     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6410     doc.SketchManager.InsertSketch True
6411     Set feature = NewestFeature()
6412     Remember "0", feature
6413     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6416     doc.ClearSelection2 True
6417     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6419     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6421     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6422     Remember "1", feature
6423     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6426     doc.ClearSelection2 True
6427     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6428     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6430     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6431     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6439     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6442     doc.ClearSelection2 True
6443     StartSketch "XY", Nothing, 0.0#
6444     p = LocalPoint(0.0#, 0.0#, 0.0#)
6445     q = p
6446     p(0) = p(0) - 0.01#
6447     p(1) = p(1) - 0.015#
6448     q(0) = q(0) + 0.01#
6449     q(1) = q(1) + 0.015#
6450     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6451     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6453     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6454     EndEntity
6455     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6456     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6457     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6459     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6461     doc.SketchManager.InsertSketch True
6462     Set feature = NewestFeature()
6463     Remember "0", feature
6464     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6467     doc.ClearSelection2 True
6468     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6470     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6472     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6473     Remember "1", feature
6474     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6477     doc.ClearSelection2 True
6478     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6480     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6481     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6482     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6490     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6493     doc.ClearSelection2 True
6494     StartSketch "XY", Nothing, 0.0#
6495     p = LocalPoint(0.0#, 0.0#, 0.0#)
6496     q = p
6497     p(0) = p(0) - 0.01#
6498     p(1) = p(1) - 0.015#
6499     q(0) = q(0) + 0.01#
6500     q(1) = q(1) + 0.015#
6501     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6502     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6504     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6505     EndEntity
6506     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6507     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6508     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6510     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6512     doc.SketchManager.InsertSketch True
6513     Set feature = NewestFeature()
6514     Remember "0", feature
6515     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6518     doc.ClearSelection2 True
6519     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6521     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6523     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6524     Remember "1", feature
6525     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6528     doc.ClearSelection2 True
6529     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6531     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6532     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6533     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6541     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6544     doc.ClearSelection2 True
6545     StartSketch "XY", Nothing, 0.0#
6546     p = LocalPoint(0.0#, 0.0#, 0.0#)
6547     q = p
6548     p(0) = p(0) - 0.01#
6549     p(1) = p(1) - 0.015#
6550     q(0) = q(0) + 0.01#
6551     q(1) = q(1) + 0.015#
6552     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6553     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6555     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6556     EndEntity
6557     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6558     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6559     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6561     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6563     doc.SketchManager.InsertSketch True
6564     Set feature = NewestFeature()
6565     Remember "0", feature
6566     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6569     doc.ClearSelection2 True
6570     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6572     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6574     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6575     Remember "1", feature
6576     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6579     doc.ClearSelection2 True
6580     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6581     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6583     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6584     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6585     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6595     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6598     doc.ClearSelection2 True
6599     StartSketch "XY", Nothing, 0.0#
6600     p = LocalPoint(0.0#, 0.0#, 0.0#)
6601     q = p
6602     p(0) = p(0) - 0.01#
6603     p(1) = p(1) - 0.015#
6604     q(0) = q(0) + 0.01#
6605     q(1) = q(1) + 0.015#
6606     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6607     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6609     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6610     EndEntity
6611     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6612     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6613     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6615     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6617     doc.SketchManager.InsertSketch True
6618     Set feature = NewestFeature()
6619     Remember "0", feature
6620     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6623     doc.ClearSelection2 True
6624     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6626     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6628     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6629     Remember "1", feature
6630     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6631     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6633     doc.ClearSelection2 True
6634     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6635     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6636     If Not IsFilletCandidate(probeCandidate) Then
6637         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6638         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6640         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6641         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6642         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6644         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6646     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6647     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6657     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6660     doc.ClearSelection2 True
6661     StartSketch "XY", Nothing, 0.0#
6662     p = LocalPoint(0.0#, 0.0#, 0.0#)
6663     q = p
6664     p(0) = p(0) - 0.01#
6665     p(1) = p(1) - 0.015#
6666     q(0) = q(0) + 0.01#
6667     q(1) = q(1) + 0.015#
6668     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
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
6682     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6685     doc.ClearSelection2 True
6686     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6688     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6690     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6691     Remember "1", feature
6692     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6695     doc.ClearSelection2 True
6696     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6697     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6698     If Not IsFilletCandidate(probeCandidate) Then
6699         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6700         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6702         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6703         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6704         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6706         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6708     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6709     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6717     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6720     doc.ClearSelection2 True
6721     StartSketch "XY", Nothing, 0.0#
6722     p = LocalPoint(0.0#, 0.0#, 0.0#)
6723     q = p
6724     p(0) = p(0) - 0.01#
6725     p(1) = p(1) - 0.015#
6726     q(0) = q(0) + 0.01#
6727     q(1) = q(1) + 0.015#
6728     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6729     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6731     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6732     EndEntity
6733     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6734     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6735     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6739     doc.SketchManager.InsertSketch True
6740     Set feature = NewestFeature()
6741     Remember "0", feature
6742     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6745     doc.ClearSelection2 True
6746     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6748     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6750     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6751     Remember "1", feature
6752     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6755     doc.ClearSelection2 True
6756     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6758     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6759     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6760     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6768     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6769     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6771     doc.ClearSelection2 True
6772     StartSketch "XY", Nothing, 0.0#
6773     p = LocalPoint(0.0#, 0.0#, 0.0#)
6774     q = p
6775     p(0) = p(0) - 0.01#
6776     p(1) = p(1) - 0.015#
6777     q(0) = q(0) + 0.01#
6778     q(1) = q(1) + 0.015#
6779     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6780     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6782     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6783     EndEntity
6784     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6785     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6786     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6788     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6790     doc.SketchManager.InsertSketch True
6791     Set feature = NewestFeature()
6792     Remember "0", feature
6793     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6796     doc.ClearSelection2 True
6797     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6799     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6801     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6802     Remember "1", feature
6803     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6806     doc.ClearSelection2 True
6807     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6809     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6810     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6811     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6819     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6822     doc.ClearSelection2 True
6823     StartSketch "XY", Nothing, 0.0#
6824     p = LocalPoint(0.0#, 0.0#, 0.0#)
6825     q = p
6826     p(0) = p(0) - 0.01#
6827     p(1) = p(1) - 0.015#
6828     q(0) = q(0) + 0.01#
6829     q(1) = q(1) + 0.015#
6830     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6831     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6833     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6834     EndEntity
6835     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6836     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6837     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6839     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6841     doc.SketchManager.InsertSketch True
6842     Set feature = NewestFeature()
6843     Remember "0", feature
6844     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6847     doc.ClearSelection2 True
6848     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6850     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6852     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6853     Remember "1", feature
6854     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6857     doc.ClearSelection2 True
6858     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6859     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6861     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
6862     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6863     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6871     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6874     doc.ClearSelection2 True
6875     StartSketch "XY", Nothing, 0.0#
6876     p = LocalPoint(0.0#, 0.0#, 0.0#)
6877     q = p
6878     p(0) = p(0) - 0.01#
6879     p(1) = p(1) - 0.015#
6880     q(0) = q(0) + 0.01#
6881     q(1) = q(1) + 0.015#
6882     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6883     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6885     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6886     EndEntity
6887     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6888     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6889     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6891     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6893     doc.SketchManager.InsertSketch True
6894     Set feature = NewestFeature()
6895     Remember "0", feature
6896     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6899     doc.ClearSelection2 True
6900     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6902     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6904     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6905     Remember "1", feature
6906     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6909     doc.ClearSelection2 True
6910     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6911     RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6913     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
6914     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6915     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6923     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6926     doc.ClearSelection2 True
6927     StartSketch "XY", Nothing, 0.0#
6928     p = LocalPoint(0.0#, 0.0#, 0.0#)
6929     q = p
6930     p(0) = p(0) - 0.01#
6931     p(1) = p(1) - 0.015#
6932     q(0) = q(0) + 0.01#
6933     q(1) = q(1) + 0.015#
6934     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6935     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6937     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6938     EndEntity
6939     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6940     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6941     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6943     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6945     doc.SketchManager.InsertSketch True
6946     Set feature = NewestFeature()
6947     Remember "0", feature
6948     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6951     doc.ClearSelection2 True
6952     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6954     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6956     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6957     Remember "1", feature
6958     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6961     doc.ClearSelection2 True
6962     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6963     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6964     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6972     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6975     doc.ClearSelection2 True
6976     StartSketch "XY", Nothing, 0.0#
6977     p = LocalPoint(0.0#, 0.0#, 0.0#)
6978     q = p
6979     p(0) = p(0) - 0.01#
6980     p(1) = p(1) - 0.015#
6981     q(0) = q(0) + 0.01#
6982     q(1) = q(1) + 0.015#
6983     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
6984     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6986     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6987     EndEntity
6988     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6989     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6990     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6994     doc.SketchManager.InsertSketch True
6995     Set feature = NewestFeature()
6996     Remember "0", feature
6997     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7000     doc.ClearSelection2 True
7001     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7003     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7005     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7006     Remember "1", feature
7007     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7010     doc.ClearSelection2 True
7011     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
7012     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7013     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7021     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7024     doc.ClearSelection2 True
7025     StartSketch "XY", Nothing, 0.0#
7026     p = LocalPoint(0.0#, 0.0#, 0.0#)
7027     q = p
7028     p(0) = p(0) - 0.01#
7029     p(1) = p(1) - 0.015#
7030     q(0) = q(0) + 0.01#
7031     q(1) = q(1) + 0.015#
7032     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7033     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7035     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7036     EndEntity
7037     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7038     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7039     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7043     doc.SketchManager.InsertSketch True
7044     Set feature = NewestFeature()
7045     Remember "0", feature
7046     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7049     doc.ClearSelection2 True
7050     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7052     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7054     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7055     Remember "1", feature
7056     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
7057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7059     doc.ClearSelection2 True
7060     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7062     doc.InsertFeatureShell 0.0015#, False
7063     Set feature = NewestFeature()
7064     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7066     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7067     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7075     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7078     doc.ClearSelection2 True
7079     StartSketch "XY", Nothing, 0.0#
7080     p = LocalPoint(0.0#, 0.0#, 0.0#)
7081     q = p
7082     p(0) = p(0) - 0.01#
7083     p(1) = p(1) - 0.015#
7084     q(0) = q(0) + 0.01#
7085     q(1) = q(1) + 0.015#
7086     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7087     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7089     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7090     EndEntity
7091     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7092     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7093     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7095     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7097     doc.SketchManager.InsertSketch True
7098     Set feature = NewestFeature()
7099     Remember "0", feature
7100     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7103     doc.ClearSelection2 True
7104     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7106     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7108     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7109     Remember "1", feature
7110     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7113     doc.ClearSelection2 True
7114     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7116     doc.InsertFeatureShell 0.002#, False
7117     Set feature = NewestFeature()
7118     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7120     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7121     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7132     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7135     doc.ClearSelection2 True
7136     StartSketch "XY", Nothing, 0.0#
7137     p = LocalPoint(0.0#, 0.0#, 0.0#)
7138     q = LocalPoint(0.06#, 0.04#, 0.0#)
7139     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7140     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7142     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7143     EndEntity
7144     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7145     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7146     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7148     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7150     doc.SketchManager.InsertSketch True
7151     Set feature = NewestFeature()
7152     Remember "0", feature
7153     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7156     doc.ClearSelection2 True
7157     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7159     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7161     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7162     Remember "1", feature
7163     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
7167     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7168     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7170     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7171     Remember "hole", feature
7172     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7175     doc.ClearSelection2 True
7176     Set axis1 = WorldAxis(1, 0, 0)
7177     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7179     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7181     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7183     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7184     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7186     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7188     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7189     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7200     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7203     doc.ClearSelection2 True
7204     StartSketch "XY", Nothing, 0.0#
7205     p = LocalPoint(0.0#, 0.0#, 0.0#)
7206     q = LocalPoint(0.06#, 0.04#, 0.0#)
7207     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7208     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7210     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7211     EndEntity
7212     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7213     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7214     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7216     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7218     doc.SketchManager.InsertSketch True
7219     Set feature = NewestFeature()
7220     Remember "0", feature
7221     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7224     doc.ClearSelection2 True
7225     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7227     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7229     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7230     Remember "1", feature
7231     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7234     doc.ClearSelection2 True
7235     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7236     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7238     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7239     Remember "hole", feature
7240     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7243     doc.ClearSelection2 True
7244     Set axis1 = WorldAxis(1, 0, 0)
7245     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7247     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7249     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7251     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7252     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7254     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7256     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7257     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7266     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7269     doc.ClearSelection2 True
7270     StartSketch "XY", Nothing, 0.0#
7271     p = LocalPoint(0.0#, 0.0#, 0.0#)
7272     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
7273     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7275     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7276     EndEntity
7277     Require segment, "Sketch entity creation failed"
7278     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7280     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7282     doc.SketchManager.InsertSketch True
7283     Set feature = NewestFeature()
7284     Remember "0", feature
7285     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7288     doc.ClearSelection2 True
7289     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7291     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7293     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7294     Remember "1", feature
7295     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7298     doc.ClearSelection2 True
7299     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7300     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7302     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7303     Remember "hole", feature
7304     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7307     doc.ClearSelection2 True
7308     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7310     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7312     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7313     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7315     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7317     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7318     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7327     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7330     doc.ClearSelection2 True
7331     StartSketch "XY", Nothing, 0.0#
7332     p = LocalPoint(0.0#, 0.0#, 0.0#)
7333     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.03#))
7334     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7336     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7337     EndEntity
7338     Require segment, "Sketch entity creation failed"
7339     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7341     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7343     doc.SketchManager.InsertSketch True
7344     Set feature = NewestFeature()
7345     Remember "0", feature
7346     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7349     doc.ClearSelection2 True
7350     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7352     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7354     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7355     Remember "1", feature
7356     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7359     doc.ClearSelection2 True
7360     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7361     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7363     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7364     Remember "hole", feature
7365     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7368     doc.ClearSelection2 True
7369     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7373     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7374     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7376     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7378     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7379     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7387     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7390     doc.ClearSelection2 True
7391     StartSketch "XY", Nothing, 0.0#
7392     p = LocalPoint(0.0#, 0.0#, 0.0#)
7393     q = p
7394     p(0) = p(0) - 0.01#
7395     p(1) = p(1) - 0.015#
7396     q(0) = q(0) + 0.01#
7397     q(1) = q(1) + 0.015#
7398     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7399     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7401     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7402     EndEntity
7403     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7404     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7405     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7407     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7409     doc.SketchManager.InsertSketch True
7410     Set feature = NewestFeature()
7411     Remember "0", feature
7412     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7415     doc.ClearSelection2 True
7416     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7418     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7420     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7421     Remember "1", feature
7422     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7425     doc.ClearSelection2 True
7426     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7427     p = LocalPoint(0.0#, 0.015#, 0.005#)
7428     q = p
7429     p(0) = p(0) - 0.0025#
7430     p(1) = p(1) - 0.0025#
7431     q(0) = q(0) + 0.0025#
7432     q(1) = q(1) + 0.0025#
7433     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7434     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7436     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7437     EndEntity
7438     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7439     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7440     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7442     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7444     doc.SketchManager.InsertSketch True
7445     Set feature = NewestFeature()
7446     Remember "boss_profile", feature
7447     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7450     doc.ClearSelection2 True
7451     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7453     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7455     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7456     Remember "boss", feature
7457     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7460     doc.ClearSelection2 True
7461     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7463     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7465     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7466     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7468     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7470     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7471     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7479     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7482     doc.ClearSelection2 True
7483     StartSketch "XY", Nothing, 0.0#
7484     p = LocalPoint(0.0#, 0.0#, 0.0#)
7485     q = p
7486     p(0) = p(0) - 0.01#
7487     p(1) = p(1) - 0.015#
7488     q(0) = q(0) + 0.01#
7489     q(1) = q(1) + 0.015#
7490     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7491     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7493     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7494     EndEntity
7495     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7496     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7497     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7499     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7501     doc.SketchManager.InsertSketch True
7502     Set feature = NewestFeature()
7503     Remember "0", feature
7504     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7507     doc.ClearSelection2 True
7508     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7510     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7512     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7513     Remember "1", feature
7514     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7517     doc.ClearSelection2 True
7518     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7519     p = LocalPoint(0.0#, 0.015#, 0.005#)
7520     q = p
7521     p(0) = p(0) - 0.003#
7522     p(1) = p(1) - 0.0025#
7523     q(0) = q(0) + 0.003#
7524     q(1) = q(1) + 0.0025#
7525     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7526     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7528     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7529     EndEntity
7530     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7531     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7532     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7534     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7536     doc.SketchManager.InsertSketch True
7537     Set feature = NewestFeature()
7538     Remember "boss_profile", feature
7539     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7542     doc.ClearSelection2 True
7543     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7545     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7547     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7548     Remember "boss", feature
7549     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7552     doc.ClearSelection2 True
7553     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7557     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7558     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7560     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7562     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7563     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7572     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7575     doc.ClearSelection2 True
7576     StartSketch "XY", Nothing, 0.0#
7577     p = LocalPoint(0.0#, 0.0#, 0.0#)
7578     q = LocalPoint(0.03#, 0.0#, 0.0#)
7579     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7580     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7582     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7583     EndEntity
7584     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7586     segment.ConstructionGeometry = False
7587     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7588     p = LocalPoint(0.03#, 0.0#, 0.0#)
7589     q = LocalPoint(0.04#, 0.01#, 0.0#)
7590     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7591     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
7592     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7594     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7595     EndEntity
7596     Require segment, "Sketch entity creation failed"
7597     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7598     p = LocalPoint(0.04#, 0.01#, 0.0#)
7599     q = LocalPoint(0.04#, 0.03#, 0.0#)
7600     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7601     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7603     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7604     EndEntity
7605     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7607     segment.ConstructionGeometry = False
7608     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7610     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7612     doc.SketchManager.InsertSketch True
7613     Set feature = NewestFeature()
7614     Remember "path", feature
7615     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7618     doc.ClearSelection2 True
7619     StartSketch "YZ", Nothing, 0.0#
7620     p = LocalPoint(0.0#, 0.0#, 0.0#)
7621     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.002#))
7622     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7624     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7625     EndEntity
7626     Require segment, "Sketch entity creation failed"
7627     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7629     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7631     doc.SketchManager.InsertSketch True
7632     Set feature = NewestFeature()
7633     Remember "profile", feature
7634     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7637     doc.ClearSelection2 True
7638     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7640     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7641     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7643     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7645     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7646     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7655     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7658     doc.ClearSelection2 True
7659     StartSketch "XY", Nothing, 0.0#
7660     p = LocalPoint(0.0#, 0.0#, 0.0#)
7661     q = LocalPoint(0.03#, 0.0#, 0.0#)
7662     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7663     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7665     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7666     EndEntity
7667     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7669     segment.ConstructionGeometry = False
7670     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7671     p = LocalPoint(0.03#, 0.0#, 0.0#)
7672     q = LocalPoint(0.04#, 0.01#, 0.0#)
7673     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7674     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2)))
7675     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7677     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7678     EndEntity
7679     Require segment, "Sketch entity creation failed"
7680     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7681     p = LocalPoint(0.04#, 0.01#, 0.0#)
7682     q = LocalPoint(0.04#, 0.03#, 0.0#)
7683     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7684     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7686     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7687     EndEntity
7688     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7690     segment.ConstructionGeometry = False
7691     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7693     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7695     doc.SketchManager.InsertSketch True
7696     Set feature = NewestFeature()
7697     Remember "path", feature
7698     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7701     doc.ClearSelection2 True
7702     StartSketch "YZ", Nothing, 0.0#
7703     p = LocalPoint(0.0#, 0.0#, 0.0#)
7704     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
7705     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7707     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7708     EndEntity
7709     Require segment, "Sketch entity creation failed"
7710     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7712     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7714     doc.SketchManager.InsertSketch True
7715     Set feature = NewestFeature()
7716     Remember "profile", feature
7717     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7720     doc.ClearSelection2 True
7721     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7723     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7724     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7726     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7728     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7729     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7738     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7741     doc.ClearSelection2 True
7742     StartSketch "XY", Nothing, 0.0#
7743     p = LocalPoint(0.0#, 0.0#, 0.0#)
7744     q = p
7745     p(0) = p(0) - 0.01#
7746     p(1) = p(1) - 0.01#
7747     q(0) = q(0) + 0.01#
7748     q(1) = q(1) + 0.01#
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
7762     Remember "bottom", feature
7763     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
7767     StartSketch "XY", Nothing, 0.03#
7768     p = LocalPoint(0.0#, 0.0#, 0.03#)
7769     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
7770     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7772     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7773     EndEntity
7774     Require segment, "Sketch entity creation failed"
7775     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7777     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7779     doc.SketchManager.InsertSketch True
7780     Set feature = NewestFeature()
7781     Remember "top", feature
7782     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7785     doc.ClearSelection2 True
7786     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7788     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7789     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7791     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7793     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7794     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7803     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7806     doc.ClearSelection2 True
7807     StartSketch "XY", Nothing, 0.0#
7808     p = LocalPoint(0.0#, 0.0#, 0.0#)
7809     q = p
7810     p(0) = p(0) - 0.01#
7811     p(1) = p(1) - 0.01#
7812     q(0) = q(0) + 0.01#
7813     q(1) = q(1) + 0.01#
7814     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7815     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7817     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7818     EndEntity
7819     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7820     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7821     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7823     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7825     doc.SketchManager.InsertSketch True
7826     Set feature = NewestFeature()
7827     Remember "bottom", feature
7828     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7831     doc.ClearSelection2 True
7832     StartSketch "XY", Nothing, 0.04#
7833     p = LocalPoint(0.0#, 0.0#, 0.04#)
7834     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
7835     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7837     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7838     EndEntity
7839     Require segment, "Sketch entity creation failed"
7840     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7842     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7844     doc.SketchManager.InsertSketch True
7845     Set feature = NewestFeature()
7846     Remember "top", feature
7847     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7850     doc.ClearSelection2 True
7851     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7853     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7854     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7856     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7858     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7859     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7868     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7874     Set feature = doc.FirstFeature()
7875     Remember "0", feature
7876     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7879     doc.ClearSelection2 True
7880     StartSketch "XY", Nothing, 0.0#
7881     p = LocalPoint(0.0#, 0.0#, 0.0#)
7882     q = p
7883     p(0) = p(0) - 0.01#
7884     p(1) = p(1) - 0.015#
7885     q(0) = q(0) + 0.01#
7886     q(1) = q(1) + 0.015#
7887     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7888     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7890     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7891     EndEntity
7892     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7893     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7894     Set widthDimension = lastDimension
7895     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7897     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7899     doc.SketchManager.InsertSketch True
7900     Set feature = NewestFeature()
7901     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7902     Set widthDimension = Nothing
7903     Remember "1", feature
7904     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7907     doc.ClearSelection2 True
7908     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7910     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7912     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7913     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7915     Set display = feature.GetFirstDisplayDimension()
7916     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7918     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7919     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7928     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7931     doc.ClearSelection2 True
7932     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7934     Set feature = doc.FirstFeature()
7935     Remember "0", feature
7936     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7939     doc.ClearSelection2 True
7940     StartSketch "XY", Nothing, 0.0#
7941     p = LocalPoint(0.0#, 0.0#, 0.0#)
7942     q = p
7943     p(0) = p(0) - 0.0125#
7944     p(1) = p(1) - 0.015#
7945     q(0) = q(0) + 0.0125#
7946     q(1) = q(1) + 0.015#
7947     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
7948     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7950     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7951     EndEntity
7952     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7953     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7954     Set widthDimension = lastDimension
7955     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7959     doc.SketchManager.InsertSketch True
7960     Set feature = NewestFeature()
7961     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7962     Set widthDimension = Nothing
7963     Remember "1", feature
7964     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7967     doc.ClearSelection2 True
7968     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7970     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7972     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7973     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7975     Set display = feature.GetFirstDisplayDimension()
7976     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7978     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7979     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7989     doc.ClearSelection2 True
7990     StartSketch "XY", Nothing, 0.015#
7991     p = LocalPoint(0.0#, 0.0#, 0.015#)
7992     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
7993     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7995     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7996     EndEntity
7997     Require segment, "Sketch entity creation failed"
7998     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8000     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8002     doc.SketchManager.InsertSketch True
8003     Set feature = NewestFeature()
8004     Remember "0", feature
8005     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8008     doc.ClearSelection2 True
8009     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8011     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8013     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8014     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8021     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
8022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8024     doc.ClearSelection2 True
8025     StartSketch "XY", Nothing, 0.02#
8026     p = LocalPoint(0.0#, 0.0#, 0.02#)
8027     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.005#))
8028     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8030     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8031     EndEntity
8032     Require segment, "Sketch entity creation failed"
8033     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8035     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8037     doc.SketchManager.InsertSketch True
8038     Set feature = NewestFeature()
8039     Remember "0", feature
8040     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8043     doc.ClearSelection2 True
8044     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8046     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8048     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8049     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8057     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8060     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8062     doc.SketchManager.Insert3DSketch True
8063     p = Array(0.0#, 0.0#, 0.0#)
8064     q = Array(0.02#, 0.0#, 0.0#)
8065     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8066     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8068     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8069     EndEntity
8070     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8072     segment.ConstructionGeometry = False
8073     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8074     p = Array(0.02#, 0.0#, 0.0#)
8075     q = Array(0.02#, 0.02#, 0.01#)
8076     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8077     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8079     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8080     EndEntity
8081     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8083     segment.ConstructionGeometry = False
8084     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8086     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8088     doc.SketchManager.Insert3DSketch True
8089     Set feature = NewestFeature()
8090     Remember "path", feature
8091     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8094     doc.ClearSelection2 True
8095     StartSketch "YZ", Nothing, 0.0#
8096     p = LocalPoint(0.0#, 0.0#, 0.0#)
8097     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8098     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8100     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8101     EndEntity
8102     Require segment, "Sketch entity creation failed"
8103     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8105     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8107     doc.SketchManager.InsertSketch True
8108     Set feature = NewestFeature()
8109     Remember "profile", feature
8110     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8113     doc.ClearSelection2 True
8114     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8116     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8117     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8119     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8121     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8122     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8130     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8133     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8135     doc.SketchManager.Insert3DSketch True
8136     p = Array(0.0#, 0.0#, 0.0#)
8137     q = Array(0.02#, 0.0#, 0.0#)
8138     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8139     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8141     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8142     EndEntity
8143     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8145     segment.ConstructionGeometry = False
8146     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8147     p = Array(0.02#, 0.0#, 0.0#)
8148     q = Array(0.02#, 0.02#, 0.015#)
8149     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8150     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8152     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8153     EndEntity
8154     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8156     segment.ConstructionGeometry = False
8157     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8161     doc.SketchManager.Insert3DSketch True
8162     Set feature = NewestFeature()
8163     Remember "path", feature
8164     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8167     doc.ClearSelection2 True
8168     StartSketch "YZ", Nothing, 0.0#
8169     p = LocalPoint(0.0#, 0.0#, 0.0#)
8170     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0015#))
8171     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8173     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8174     EndEntity
8175     Require segment, "Sketch entity creation failed"
8176     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8178     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8180     doc.SketchManager.InsertSketch True
8181     Set feature = NewestFeature()
8182     Remember "profile", feature
8183     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8186     doc.ClearSelection2 True
8187     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8189     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8190     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8192     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8194     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8195     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8204     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8207     doc.ClearSelection2 True
8208     StartSketch "XY", Nothing, 0.0#
8209     p = LocalPoint(0.0#, 0.0#, 0.0#)
8210     q = p
8211     p(0) = p(0) - 0.01#
8212     p(1) = p(1) - 0.015#
8213     q(0) = q(0) + 0.01#
8214     q(1) = q(1) + 0.015#
8215     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8216     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8218     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8219     EndEntity
8220     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8221     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8222     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8224     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8226     doc.SketchManager.InsertSketch True
8227     Set feature = NewestFeature()
8228     Remember "0", feature
8229     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8232     doc.ClearSelection2 True
8233     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8235     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8237     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8238     Remember "1", feature
8239     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8242     doc.ClearSelection2 True
8243     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8245     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8247     doc.GraphicsRedraw2
8248     Set feature = lastFeature
8249     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8258     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8261     doc.ClearSelection2 True
8262     StartSketch "XY", Nothing, 0.0#
8263     p = LocalPoint(0.0#, 0.0#, 0.0#)
8264     q = p
8265     p(0) = p(0) - 0.01#
8266     p(1) = p(1) - 0.015#
8267     q(0) = q(0) + 0.01#
8268     q(1) = q(1) + 0.015#
8269     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8270     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8272     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8273     EndEntity
8274     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8275     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8276     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8278     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8280     doc.SketchManager.InsertSketch True
8281     Set feature = NewestFeature()
8282     Remember "0", feature
8283     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
8287     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8289     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8291     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8292     Remember "1", feature
8293     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8296     doc.ClearSelection2 True
8297     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8299     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8301     doc.GraphicsRedraw2
8302     Set feature = lastFeature
8303     Remember "2", feature
8304     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8307     doc.ClearSelection2 True
8308     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8310     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8312     doc.GraphicsRedraw2
8313     Set feature = lastFeature
8314     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8321     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8324     doc.ClearSelection2 True
8325     StartSketch "XY", Nothing, 0.0#
8326     p = LocalPoint(0.0#, 0.0#, 0.0#)
8327     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.0025#))
8328     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8330     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8331     EndEntity
8332     Require segment, "Sketch entity creation failed"
8333     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8337     doc.SketchManager.InsertSketch True
8338     Set feature = NewestFeature()
8339     Remember "0", feature
8340     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8343     doc.ClearSelection2 True
8344     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8346     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8348     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8349     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8357     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8360     doc.ClearSelection2 True
8361     StartSketch "XY", Nothing, 0.0#
8362     p = LocalPoint(0.0#, 0.0#, 0.0#)
8363     q = LocalPoint(0.1#, 0.06#, 0.0#)
8364     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8365     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8367     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8368     EndEntity
8369     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8370     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8371     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8375     doc.SketchManager.InsertSketch True
8376     Set feature = NewestFeature()
8377     Remember "0", feature
8378     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8381     doc.ClearSelection2 True
8382     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8383     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8391     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8394     doc.ClearSelection2 True
8395     StartSketch "XY", Nothing, 0.0#
8396     p = LocalPoint(0.0#, 0.0#, 0.0#)
8397     q = LocalPoint(0.1#, 0.06#, 0.0#)
8398     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8399     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8401     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8402     EndEntity
8403     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8404     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8405     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8407     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8409     doc.SketchManager.InsertSketch True
8410     Set feature = NewestFeature()
8411     Remember "0", feature
8412     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8415     doc.ClearSelection2 True
8416     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8417     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8426     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8429     doc.ClearSelection2 True
8430     StartSketch "XY", Nothing, 0.0#
8431     p = LocalPoint(0.0#, 0.0#, 0.0#)
8432     q = LocalPoint(0.1#, 0.06#, 0.0#)
8433     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8434     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8436     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8437     EndEntity
8438     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8439     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8440     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8442     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8444     doc.SketchManager.InsertSketch True
8445     Set feature = NewestFeature()
8446     Remember "0", feature
8447     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8450     doc.ClearSelection2 True
8451     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8452     Remember "1", feature
8453     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8456     doc.ClearSelection2 True
8457     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8458     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8459     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8468     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8471     doc.ClearSelection2 True
8472     StartSketch "XY", Nothing, 0.0#
8473     p = LocalPoint(0.0#, 0.0#, 0.0#)
8474     q = LocalPoint(0.1#, 0.06#, 0.0#)
8475     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8476     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8478     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8479     EndEntity
8480     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8481     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8482     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8484     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8486     doc.SketchManager.InsertSketch True
8487     Set feature = NewestFeature()
8488     Remember "0", feature
8489     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8492     doc.ClearSelection2 True
8493     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8494     Remember "1", feature
8495     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8498     doc.ClearSelection2 True
8499     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8500     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8501     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8510     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8513     doc.ClearSelection2 True
8514     StartSketch "XY", Nothing, 0.0#
8515     p = LocalPoint(0.0#, 0.0#, 0.0#)
8516     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
8530     Remember "0", feature
8531     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8534     doc.ClearSelection2 True
8535     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8536     Remember "1", feature
8537     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8540     doc.ClearSelection2 True
8541     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8542     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8543     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8552     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8555     doc.ClearSelection2 True
8556     StartSketch "XY", Nothing, 0.0#
8557     p = LocalPoint(0.0#, 0.0#, 0.0#)
8558     q = LocalPoint(0.1#, 0.06#, 0.0#)
8559     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8560     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8562     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8563     EndEntity
8564     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8565     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8566     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8570     doc.SketchManager.InsertSketch True
8571     Set feature = NewestFeature()
8572     Remember "0", feature
8573     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8576     doc.ClearSelection2 True
8577     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8578     Remember "1", feature
8579     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8582     doc.ClearSelection2 True
8583     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8584     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8585     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8594     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8597     doc.ClearSelection2 True
8598     StartSketch "XY", Nothing, 0.0#
8599     p = LocalPoint(0.0#, 0.0#, 0.0#)
8600     q = LocalPoint(0.1#, 0.06#, 0.0#)
8601     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8602     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8604     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8605     EndEntity
8606     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8607     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8608     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8610     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8612     doc.SketchManager.InsertSketch True
8613     Set feature = NewestFeature()
8614     Remember "0", feature
8615     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8618     doc.ClearSelection2 True
8619     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8620     Remember "1", feature
8621     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8624     doc.ClearSelection2 True
8625     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8626     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8627     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8637     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8640     doc.ClearSelection2 True
8641     StartSketch "XY", Nothing, 0.0#
8642     p = LocalPoint(0.0#, 0.0#, 0.0#)
8643     q = LocalPoint(0.1#, 0.06#, 0.0#)
8644     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8645     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8647     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8648     EndEntity
8649     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8650     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8651     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8655     doc.SketchManager.InsertSketch True
8656     Set feature = NewestFeature()
8657     Remember "0", feature
8658     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8661     doc.ClearSelection2 True
8662     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8663     Remember "1", feature
8664     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8667     doc.ClearSelection2 True
8668     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8669     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8670     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8671     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8681     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8684     doc.ClearSelection2 True
8685     StartSketch "XY", Nothing, 0.0#
8686     p = LocalPoint(0.0#, 0.0#, 0.0#)
8687     q = LocalPoint(0.1#, 0.06#, 0.0#)
8688     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8689     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8691     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8692     EndEntity
8693     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8694     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8695     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8697     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8699     doc.SketchManager.InsertSketch True
8700     Set feature = NewestFeature()
8701     Remember "0", feature
8702     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8705     doc.ClearSelection2 True
8706     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8707     Remember "1", feature
8708     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8711     doc.ClearSelection2 True
8712     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8713     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8714     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8715     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8724     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8727     doc.ClearSelection2 True
8728     StartSketch "XY", Nothing, 0.0#
8729     p = LocalPoint(0.0#, 0.0#, 0.0#)
8730     q = LocalPoint(0.1#, 0.06#, 0.0#)
8731     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8732     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8734     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8735     EndEntity
8736     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8737     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8738     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8742     doc.SketchManager.InsertSketch True
8743     Set feature = NewestFeature()
8744     Remember "0", feature
8745     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8748     doc.ClearSelection2 True
8749     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8750     Remember "1", feature
8751     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8754     doc.ClearSelection2 True
8755     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8756     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#, 0)
8757     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8770     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8773     doc.ClearSelection2 True
8774     StartSketch "XY", Nothing, 0.0#
8775     p = LocalPoint(0.0#, 0.0#, 0.0#)
8776     q = LocalPoint(0.1#, 0.06#, 0.0#)
8777     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8778     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8780     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8781     EndEntity
8782     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8783     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8784     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8786     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8788     doc.SketchManager.InsertSketch True
8789     Set feature = NewestFeature()
8790     Remember "0", feature
8791     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8794     doc.ClearSelection2 True
8795     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8796     Remember "1", feature
8797     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 2, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""k_factor"": 0.3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8800     doc.ClearSelection2 True
8801     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8802     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)
8803     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8812     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8815     doc.ClearSelection2 True
8816     StartSketch "XY", Nothing, 0.0#
8817     p = LocalPoint(0.0#, 0.0#, 0.0#)
8818     q = LocalPoint(0.1#, 0.06#, 0.0#)
8819     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8820     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8822     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8823     EndEntity
8824     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8825     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8826     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8828     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8830     doc.SketchManager.InsertSketch True
8831     Set feature = NewestFeature()
8832     Remember "0", feature
8833     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8836     doc.ClearSelection2 True
8837     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8838     Remember "1", feature
8839     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8842     doc.ClearSelection2 True
8843     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8844     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8845     Set flangeEdges(0) = segment
8846     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8847     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8848     Set flangeEdges(1) = segment
8849     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8850     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8851     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8852     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8861     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8864     doc.ClearSelection2 True
8865     StartSketch "XY", Nothing, 0.0#
8866     p = LocalPoint(0.0#, 0.0#, 0.0#)
8867     q = LocalPoint(0.1#, 0.06#, 0.0#)
8868     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8869     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8871     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8872     EndEntity
8873     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8874     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8875     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8877     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8879     doc.SketchManager.InsertSketch True
8880     Set feature = NewestFeature()
8881     Remember "0", feature
8882     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8885     doc.ClearSelection2 True
8886     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8887     Remember "1", feature
8888     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8891     doc.ClearSelection2 True
8892     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8893     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8894     Set flangeEdges(0) = segment
8895     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8896     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8897     Set flangeEdges(1) = segment
8898     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8899     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8900     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8901     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8910     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8913     doc.ClearSelection2 True
8914     StartSketch "XY", Nothing, 0.0#
8915     p = LocalPoint(0.0#, 0.0#, 0.0#)
8916     q = LocalPoint(0.1#, 0.06#, 0.0#)
8917     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8918     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8920     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8921     EndEntity
8922     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8923     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8924     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8926     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8928     doc.SketchManager.InsertSketch True
8929     Set feature = NewestFeature()
8930     Remember "0", feature
8931     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8934     doc.ClearSelection2 True
8935     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8936     Remember "1", feature
8937     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8940     doc.ClearSelection2 True
8941     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8942     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8943     Set flangeEdges(0) = segment
8944     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8945     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8946     Set flangeEdges(1) = segment
8947     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8948     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8949     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8950     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8959     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8962     doc.ClearSelection2 True
8963     StartSketch "XY", Nothing, 0.0#
8964     p = LocalPoint(0.0#, 0.0#, 0.0#)
8965     q = LocalPoint(0.1#, 0.06#, 0.0#)
8966     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
8967     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8969     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8970     EndEntity
8971     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8972     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8973     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8975     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8977     doc.SketchManager.InsertSketch True
8978     Set feature = NewestFeature()
8979     Remember "0", feature
8980     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8983     doc.ClearSelection2 True
8984     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8985     Remember "1", feature
8986     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8989     doc.ClearSelection2 True
8990     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8991     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8992     Set flangeEdges(0) = segment
8993     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8994     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8995     Set flangeEdges(1) = segment
8996     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8997     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8998     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8999     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9008     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9011     doc.ClearSelection2 True
9012     StartSketch "XY", Nothing, 0.0#
9013     p = LocalPoint(0.0#, 0.0#, 0.0#)
9014     q = LocalPoint(0.1#, 0.06#, 0.0#)
9015     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9016     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9018     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9019     EndEntity
9020     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9021     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9022     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9024     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9026     doc.SketchManager.InsertSketch True
9027     Set feature = NewestFeature()
9028     Remember "0", feature
9029     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9032     doc.ClearSelection2 True
9033     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9034     Remember "1", feature
9035     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9038     doc.ClearSelection2 True
9039     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9040     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9041     Set flangeEdges(0) = segment
9042     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9043     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9044     Set flangeEdges(1) = segment
9045     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9046     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#, 0)
9047     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
9048     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9057     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9060     doc.ClearSelection2 True
9061     StartSketch "XY", Nothing, 0.0#
9062     p = LocalPoint(0.0#, 0.0#, 0.0#)
9063     q = LocalPoint(0.1#, 0.06#, 0.0#)
9064     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9065     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9067     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9068     EndEntity
9069     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9070     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9071     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9073     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9075     doc.SketchManager.InsertSketch True
9076     Set feature = NewestFeature()
9077     Remember "0", feature
9078     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9081     doc.ClearSelection2 True
9082     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9083     Remember "1", feature
9084     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9085     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9087     doc.ClearSelection2 True
9088     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9089     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9090     Set flangeEdges(0) = segment
9091     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9092     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9093     Set flangeEdges(1) = segment
9094     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9095     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#, 0)
9096     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9097     Remember "2", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9106     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9109     doc.ClearSelection2 True
9110     StartSketch "XY", Nothing, 0.0#
9111     p = LocalPoint(0.0#, 0.0#, 0.0#)
9112     q = LocalPoint(0.1#, 0.06#, 0.0#)
9113     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9114     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9116     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9117     EndEntity
9118     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9119     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9120     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9122     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9124     doc.SketchManager.InsertSketch True
9125     Set feature = NewestFeature()
9126     Remember "0", feature
9127     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9130     doc.ClearSelection2 True
9131     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9132     Remember "1", feature
9133     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9136     doc.ClearSelection2 True
9137     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9138     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9139     Remember "2", feature
9140     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9143     doc.ClearSelection2 True
9144     p = Array(0.05#, 0.06#, 0.022#)
9145     p(2) = FlangeTop(p(2), 2, 1)
9146     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9147     Remember "3", feature
End Sub

Private Sub Build57()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9156     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9159     doc.ClearSelection2 True
9160     StartSketch "XY", Nothing, 0.0#
9161     p = LocalPoint(0.0#, 0.0#, 0.0#)
9162     q = LocalPoint(0.1#, 0.06#, 0.0#)
9163     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9164     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9166     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9167     EndEntity
9168     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9169     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9170     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9172     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9174     doc.SketchManager.InsertSketch True
9175     Set feature = NewestFeature()
9176     Remember "0", feature
9177     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9180     doc.ClearSelection2 True
9181     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9182     Remember "1", feature
9183     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9186     doc.ClearSelection2 True
9187     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9188     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9189     Remember "2", feature
9190     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9193     doc.ClearSelection2 True
9194     p = Array(0.05#, 0.06#, 0.022#)
9195     p(2) = FlangeTop(p(2), 2, 1)
9196     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9197     Remember "3", feature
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
9218     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9221     doc.ClearSelection2 True
9222     StartSketch "XY", Nothing, 0.0#
9223     p = LocalPoint(0.0#, 0.0#, 0.0#)
9224     q = LocalPoint(0.1#, 0.06#, 0.0#)
9225     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9226     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9228     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9229     EndEntity
9230     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9231     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9232     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9234     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9236     doc.SketchManager.InsertSketch True
9237     Set feature = NewestFeature()
9238     Remember "0", feature
9239     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9242     doc.ClearSelection2 True
9243     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9244     Remember "1", feature
9245     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9248     doc.ClearSelection2 True
9249     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9250     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9251     Remember "2", feature
9252     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9255     doc.ClearSelection2 True
9256     p = Array(0.05#, 0.06#, 0.022#)
9257     p(2) = FlangeTop(p(2), 2, 1)
9258     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9259     Remember "3", feature
End Sub

Private Sub Build62()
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
9295     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9298     doc.ClearSelection2 True
9299     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9300     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9301     Remember "2", feature
9302     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9305     doc.ClearSelection2 True
9306     p = Array(0.05#, 0.06#, 0.022#)
9307     p(2) = FlangeTop(p(2), 2, 1)
9308     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9309     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9318     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9321     doc.ClearSelection2 True
9322     StartSketch "XY", Nothing, 0.0#
9323     p = LocalPoint(0.0#, 0.0#, 0.0#)
9324     q = LocalPoint(0.1#, 0.06#, 0.0#)
9325     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9326     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9328     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9329     EndEntity
9330     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9331     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9332     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9334     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9336     doc.SketchManager.InsertSketch True
9337     Set feature = NewestFeature()
9338     Remember "0", feature
9339     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
9343     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9344     Remember "1", feature
9345     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9348     doc.ClearSelection2 True
9349     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9350     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9351     Set flangeEdges(0) = segment
9352     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9353     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9354     Set flangeEdges(1) = segment
9355     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9356     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9357     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9358     Remember "2", feature
9359     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9362     doc.ClearSelection2 True
9363     Set feature = FoldedFlatPattern()
9364     Remember "3", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9373     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9376     doc.ClearSelection2 True
9377     StartSketch "XY", Nothing, 0.0#
9378     p = LocalPoint(0.0#, 0.0#, 0.0#)
9379     q = LocalPoint(0.1#, 0.06#, 0.0#)
9380     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9381     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9383     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9384     EndEntity
9385     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9386     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9387     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9391     doc.SketchManager.InsertSketch True
9392     Set feature = NewestFeature()
9393     Remember "0", feature
9394     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9397     doc.ClearSelection2 True
9398     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9399     Remember "1", feature
9400     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9403     doc.ClearSelection2 True
9404     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9405     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#, 0)
9406     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9418     doc.ClearSelection2 True
9419     StartSketch "XY", Nothing, 0.0#
9420     p = LocalPoint(0.0#, 0.0#, 0.0#)
9421     q = LocalPoint(0.1#, 0.06#, 0.0#)
9422     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9423     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9425     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9426     EndEntity
9427     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9428     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9429     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9431     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9433     doc.SketchManager.InsertSketch True
9434     Set feature = NewestFeature()
9435     Remember "0", feature
9436     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9439     doc.ClearSelection2 True
9440     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9441     Remember "1", feature
9442     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9445     doc.ClearSelection2 True
9446     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9447     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
9448     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9457     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9460     doc.ClearSelection2 True
9461     StartSketch "XY", Nothing, 0.0#
9462     p = LocalPoint(0.0#, 0.0#, 0.0#)
9463     q = LocalPoint(0.1#, 0.06#, 0.0#)
9464     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9465     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9467     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9468     EndEntity
9469     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9470     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9471     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9473     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9475     doc.SketchManager.InsertSketch True
9476     Set feature = NewestFeature()
9477     Remember "0", feature
9478     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9481     doc.ClearSelection2 True
9482     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9483     Remember "1", feature
9484     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9487     doc.ClearSelection2 True
9488     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9489     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
9490     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9499     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9502     doc.ClearSelection2 True
9503     StartSketch "XY", Nothing, 0.0#
9504     p = LocalPoint(0.0#, 0.0#, 0.0#)
9505     q = LocalPoint(0.1#, 0.06#, 0.0#)
9506     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9507     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9509     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9510     EndEntity
9511     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9512     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9513     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9515     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9517     doc.SketchManager.InsertSketch True
9518     Set feature = NewestFeature()
9519     Remember "0", feature
9520     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9523     doc.ClearSelection2 True
9524     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9525     Remember "1", feature
9526     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9529     doc.ClearSelection2 True
9530     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9531     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0)
9532     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9540     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9543     doc.ClearSelection2 True
9544     StartSketch "XY", Nothing, 0.0#
9545     p = LocalPoint(0.0#, 0.0#, 0.0#)
9546     q = LocalPoint(0.1#, 0.06#, 0.0#)
9547     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9548     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9550     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9551     EndEntity
9552     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9553     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9554     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9556     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9558     doc.SketchManager.InsertSketch True
9559     Set feature = NewestFeature()
9560     Remember "0", feature
9561     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9564     doc.ClearSelection2 True
9565     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9566     Remember "1", feature
9567     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9572     doc.ClearSelection2 True
9573     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9574     Set feature = BreakCornerFeature(0.003#)
9575     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9583     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9586     doc.ClearSelection2 True
9587     StartSketch "XY", Nothing, 0.0#
9588     p = LocalPoint(0.0#, 0.0#, 0.0#)
9589     q = LocalPoint(0.1#, 0.06#, 0.0#)
9590     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9591     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9593     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9594     EndEntity
9595     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9596     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9597     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9601     doc.SketchManager.InsertSketch True
9602     Set feature = NewestFeature()
9603     Remember "0", feature
9604     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9607     doc.ClearSelection2 True
9608     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9609     Remember "1", feature
9610     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9613     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9615     doc.ClearSelection2 True
9616     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9617     Set feature = BreakCornerFeature(0.005#)
9618     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9626     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9629     doc.ClearSelection2 True
9630     StartSketch "XY", Nothing, 0.0#
9631     p = LocalPoint(0.0#, 0.0#, 0.0#)
9632     q = LocalPoint(0.1#, 0.06#, 0.0#)
9633     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9634     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9636     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9637     EndEntity
9638     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9639     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9640     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9644     doc.SketchManager.InsertSketch True
9645     Set feature = NewestFeature()
9646     Remember "0", feature
9647     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9650     doc.ClearSelection2 True
9651     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9652     Remember "1", feature
9653     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9656     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9658     doc.ClearSelection2 True
9659     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9660     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9661     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9662     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9663     Set feature = BreakCornerFeature(0.003#)
9664     Remember "2", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9673     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9676     doc.ClearSelection2 True
9677     StartSketch "XY", Nothing, 0.0#
9678     p = LocalPoint(0.0#, 0.0#, 0.0#)
9679     q = LocalPoint(0.1#, 0.06#, 0.0#)
9680     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9681     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9683     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9684     EndEntity
9685     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9686     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9687     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9689     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9691     doc.SketchManager.InsertSketch True
9692     Set feature = NewestFeature()
9693     Remember "0", feature
9694     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9697     doc.ClearSelection2 True
9698     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9699     Remember "1", feature
9700     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9703     doc.ClearSelection2 True
9704     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9705     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9707     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9708     Remember "hole", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9719     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9722     doc.ClearSelection2 True
9723     StartSketch "XY", Nothing, 0.0#
9724     p = LocalPoint(0.0#, 0.0#, 0.0#)
9725     q = LocalPoint(0.1#, 0.06#, 0.0#)
9726     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9727     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9729     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9730     EndEntity
9731     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9732     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9733     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9737     doc.SketchManager.InsertSketch True
9738     Set feature = NewestFeature()
9739     Remember "0", feature
9740     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9743     doc.ClearSelection2 True
9744     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9745     Remember "1", feature
9746     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9749     doc.ClearSelection2 True
9750     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9751     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9753     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9754     Remember "hole", feature
9755     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9758     doc.ClearSelection2 True
9759     Set axis1 = WorldAxis(1, 0, 0)
9760     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9762     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9764     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9766     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9767     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9769     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9771     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9772     Remember "pattern", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9783     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9786     doc.ClearSelection2 True
9787     StartSketch "XY", Nothing, 0.0#
9788     p = LocalPoint(0.0#, 0.0#, 0.0#)
9789     q = LocalPoint(0.1#, 0.06#, 0.0#)
9790     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9791     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9793     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9794     EndEntity
9795     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9796     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9797     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9799     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9801     doc.SketchManager.InsertSketch True
9802     Set feature = NewestFeature()
9803     Remember "0", feature
9804     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9809     Remember "1", feature
9810     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9813     doc.ClearSelection2 True
9814     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9815     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9817     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9818     Remember "hole", feature
9819     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9822     doc.ClearSelection2 True
9823     Set axis1 = WorldAxis(1, 0, 0)
9824     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9826     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9828     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9830     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9831     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9833     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9835     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9836     Remember "pattern", feature
9837     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9840     doc.ClearSelection2 True
9841     Set feature = ReferencePlane("YZ", 0.05#)
9842     Remember "4", feature
9843     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9846     doc.ClearSelection2 True
9847     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9849     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9851     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9852     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9854     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9855     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9857     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9859     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9860     Remember "5", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9871     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9874     doc.ClearSelection2 True
9875     StartSketch "XY", Nothing, 0.0#
9876     p = LocalPoint(0.0#, 0.0#, 0.0#)
9877     q = LocalPoint(0.1#, 0.06#, 0.0#)
9878     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
9879     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9881     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9882     EndEntity
9883     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9884     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9885     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9887     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9889     doc.SketchManager.InsertSketch True
9890     Set feature = NewestFeature()
9891     Remember "0", feature
9892     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9895     doc.ClearSelection2 True
9896     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9897     Remember "1", feature
9898     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9901     doc.ClearSelection2 True
9902     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9903     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9905     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9906     Remember "hole", feature
9907     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9910     doc.ClearSelection2 True
9911     Set axis1 = WorldAxis(1, 0, 0)
9912     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9914     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9916     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9918     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9919     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9921     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9923     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9924     Remember "pattern", feature
9925     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9928     doc.ClearSelection2 True
9929     Set feature = ReferencePlane("YZ", 0.05#)
9930     Remember "4", feature
9931     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9934     doc.ClearSelection2 True
9935     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9937     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9939     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9940     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9942     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9943     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9945     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9947     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9948     Remember "5", feature
9949     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9952     doc.ClearSelection2 True
9953     Set feature = FoldedFlatPattern()
9954     Remember "6", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9960     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9963     doc.ClearSelection2 True
9964     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9965     Set feature = InsertComponent("P01a", "block", transform, True)
9966     Remember "0", feature
9967     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9970     doc.ClearSelection2 True
9971     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9972     Set feature = InsertComponent("P02a", "ring", transform, False)
9973     Remember "1", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9979     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9982     doc.ClearSelection2 True
9983     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9984     Set feature = InsertComponent("P01a", "block", transform, True)
9985     Remember "0", feature
9986     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9989     doc.ClearSelection2 True
9990     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9991     Set feature = InsertComponent("P02a", "ring", transform, False)
9992     Remember "1", feature
9993     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9996     doc.ClearSelection2 True
9997     Set feature = components("block")
9998     Ground feature, False
9999     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
10005     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10008     doc.ClearSelection2 True
10009     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10010     Set feature = InsertComponent("P01a", "block", transform, True)
10011     Remember "0", feature
10012     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10017     Set feature = InsertComponent("P02a", "ring", transform, False)
10018     Remember "1", feature
10019     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
10020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10022     doc.ClearSelection2 True
10023     Set feature = components("ring")
10024     Ground feature, True
10025     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
10031     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10034     doc.ClearSelection2 True
10035     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10036     Set feature = InsertComponent("P01a", "block", transform, True)
10037     Remember "0", feature
10038     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10039     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10041     doc.ClearSelection2 True
10042     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10043     Set feature = InsertComponent("P02a", "ring", transform, False)
10044     Remember "1", feature
10045     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
10046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10048     doc.ClearSelection2 True
10049     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
10051     feature.Visible = 0
10052     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
10058     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10061     doc.ClearSelection2 True
10062     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10063     Set feature = InsertComponent("P01a", "block", transform, True)
10064     Remember "0", feature
10065     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10068     doc.ClearSelection2 True
10069     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10070     Set feature = InsertComponent("P02a", "ring", transform, False)
10071     Remember "1", feature
10072     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
10073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10075     doc.ClearSelection2 True
10076     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
10078     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
10079     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10085     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10088     doc.ClearSelection2 True
10089     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10090     Set feature = InsertComponent("P01a", "block", transform, True)
10091     Remember "0", feature
10092     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10095     doc.ClearSelection2 True
10096     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10097     Set feature = InsertComponent("P02a", "ring", transform, False)
10098     Remember "1", feature
10099     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10102     doc.ClearSelection2 True
10103     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10105     doc.ClearSelection2 True
10106     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10107     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10108     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10109     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10115     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10118     doc.ClearSelection2 True
10119     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10120     Set feature = InsertComponent("P01a", "block", transform, True)
10121     Remember "0", feature
10122     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10125     doc.ClearSelection2 True
10126     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10127     Set feature = InsertComponent("P02a", "ring", transform, False)
10128     Remember "1", feature
10129     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10132     doc.ClearSelection2 True
10133     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10135     doc.ClearSelection2 True
10136     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10137     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10138     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10139     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10145     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10148     doc.ClearSelection2 True
10149     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10150     Set feature = InsertComponent("P01a", "block", transform, True)
10151     Remember "0", feature
10152     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10155     doc.ClearSelection2 True
10156     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10157     Set feature = InsertComponent("P02a", "ring", transform, False)
10158     Remember "1", feature
10159     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10162     doc.ClearSelection2 True
10163     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10165     doc.ClearSelection2 True
10166     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10167     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10168     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10169     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10175     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10178     doc.ClearSelection2 True
10179     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10180     Set feature = InsertComponent("P01a", "block", transform, True)
10181     Remember "0", feature
10182     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10185     doc.ClearSelection2 True
10186     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10187     Set feature = InsertComponent("P02a", "ring", transform, False)
10188     Remember "1", feature
10189     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10192     doc.ClearSelection2 True
10193     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10195     doc.ClearSelection2 True
10196     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10197     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10198     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10199     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10205     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10208     doc.ClearSelection2 True
10209     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10210     Set feature = InsertComponent("P01a", "block", transform, True)
10211     Remember "0", feature
10212     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10215     doc.ClearSelection2 True
10216     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10217     Set feature = InsertComponent("P02a", "ring", transform, False)
10218     Remember "1", feature
10219     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10222     doc.ClearSelection2 True
10223     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10225     doc.ClearSelection2 True
10226     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10227     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10228     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10229     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10235     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10238     doc.ClearSelection2 True
10239     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10240     Set feature = InsertComponent("P01a", "block", transform, True)
10241     Remember "0", feature
10242     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10245     doc.ClearSelection2 True
10246     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10247     Set feature = InsertComponent("P02a", "ring", transform, False)
10248     Remember "1", feature
10249     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10252     doc.ClearSelection2 True
10253     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10255     doc.ClearSelection2 True
10256     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10257     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10258     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10259     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10265     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10268     doc.ClearSelection2 True
10269     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10270     Set feature = InsertComponent("P03a", "P03a", transform, True)
10271     Remember "0", feature
10272     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10275     doc.ClearSelection2 True
10276     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10277     Set feature = InsertComponent("P16a", "P16a", transform, False)
10278     Remember "1", feature
10279     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10282     doc.ClearSelection2 True
10283     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10285     doc.ClearSelection2 True
10286     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10287     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10288     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10289     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10291     doc.ClearSelection2 True
10292     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10293     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10294     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10295     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
10301     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10304     doc.ClearSelection2 True
10305     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10306     Set feature = InsertComponent("P03a", "P03a", transform, True)
10307     Remember "0", feature
10308     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10311     doc.ClearSelection2 True
10312     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10313     Set feature = InsertComponent("P16a", "P16a", transform, False)
10314     Remember "1", feature
10315     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10318     doc.ClearSelection2 True
10319     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10321     doc.ClearSelection2 True
10322     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10323     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10324     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10325     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10327     doc.ClearSelection2 True
10328     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10329     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10330     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10331     Remember "2", feature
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
10343     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10346     doc.ClearSelection2 True
10347     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10348     Set feature = InsertComponent("P01a", "P01a", transform, True)
10349     Remember "0", feature
10350     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10353     doc.ClearSelection2 True
10354     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10355     Set feature = InsertComponent("P16a", "P16a", transform, False)
10356     Remember "1", feature
10357     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10360     doc.ClearSelection2 True
10361     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10362     tangentTry = 0
10363     tangentAlign = 1
10364     tangentLog = ""
10365     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10367         doc.ClearSelection2 True
10368         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10369         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10370         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10371         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10372         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10373         If tangentOk Then Exit Do
10374         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10375         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10377         doc.EditUndo2 1
10378         tangentAlign = 1 - tangentAlign
10379         tangentTry = tangentTry + 1
    Loop
10381     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10382     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10383     Remember "2", feature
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
10395     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10398     doc.ClearSelection2 True
10399     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10400     Set feature = InsertComponent("P01a", "P01a", transform, True)
10401     Remember "0", feature
10402     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10405     doc.ClearSelection2 True
10406     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10407     Set feature = InsertComponent("P16a", "P16a", transform, False)
10408     Remember "1", feature
10409     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10412     doc.ClearSelection2 True
10413     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10414     tangentTry = 0
10415     tangentAlign = 0
10416     tangentLog = ""
10417     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10419         doc.ClearSelection2 True
10420         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10421         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10422         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10423         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10424         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10425         If tangentOk Then Exit Do
10426         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10427         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10429         doc.EditUndo2 1
10430         tangentAlign = 1 - tangentAlign
10431         tangentTry = tangentTry + 1
    Loop
10433     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10434     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10435     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10444     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10447     doc.ClearSelection2 True
10448     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10449     Set feature = InsertComponent("P01a", "block", transform, True)
10450     Remember "0", feature
10451     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10454     doc.ClearSelection2 True
10455     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10456     Set feature = InsertComponent("P02a", "ring", transform, False)
10457     Remember "1", feature
10458     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10461     doc.ClearSelection2 True
10462     Set axis1 = WorldAxis(1, 0, 0)
10463     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10465     doc.ClearSelection2 True
10466     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10468     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10470     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10472     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10474     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10476     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10478     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10479     Remember "2", feature
End Sub

Private Sub Build91()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10488     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10491     doc.ClearSelection2 True
10492     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10493     Set feature = InsertComponent("P01a", "block", transform, True)
10494     Remember "0", feature
10495     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10498     doc.ClearSelection2 True
10499     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10500     Set feature = InsertComponent("P02a", "ring", transform, False)
10501     Remember "1", feature
10502     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10503     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10505     doc.ClearSelection2 True
10506     Set axis1 = WorldAxis(1, 0, 0)
10507     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10509     doc.ClearSelection2 True
10510     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10512     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10514     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10516     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10518     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10520     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10522     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10523     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10529     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10532     doc.ClearSelection2 True
10533     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10534     Set feature = InsertComponent("P01a", "block", transform, True)
10535     Remember "0", feature
10536     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10539     doc.ClearSelection2 True
10540     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10541     Set feature = InsertComponent("P02a", "ring", transform, False)
10542     Remember "1", feature
10543     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10546     doc.ClearSelection2 True
10547     AddConfigurationState "second", Array("ring"), "master"
10548     Set feature = lastFeature
10549     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10555     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10558     doc.ClearSelection2 True
10559     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10560     Set feature = InsertComponent("P01a", "block", transform, True)
10561     Remember "0", feature
10562     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10565     doc.ClearSelection2 True
10566     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10567     Set feature = InsertComponent("P02a", "ring", transform, False)
10568     Remember "1", feature
10569     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10572     doc.ClearSelection2 True
10573     AddConfigurationState "second", Array("ring"), "second"
10574     Set feature = lastFeature
10575     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10581     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10584     doc.ClearSelection2 True
10585     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10586     Set feature = InsertComponent("P01a", "block", transform, True)
10587     Remember "0", feature
10588     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10591     doc.ClearSelection2 True
10592     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10593     Set feature = InsertComponent("P02a", "ring", transform, False)
10594     Remember "1", feature
10595     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10598     doc.ClearSelection2 True
10599     AddDisplayStateState "View1", Array("ring"), "Default"
10600     Set feature = lastFeature
10601     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim transform As Variant
10607     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10610     doc.ClearSelection2 True
10611     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10612     Set feature = InsertComponent("P01a", "block", transform, True)
10613     Remember "0", feature
10614     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10617     doc.ClearSelection2 True
10618     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10619     Set feature = InsertComponent("P02a", "ring", transform, False)
10620     Remember "1", feature
10621     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10624     doc.ClearSelection2 True
10625     AddDisplayStateState "View1", Array("ring"), "View1"
10626     Set feature = lastFeature
10627     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10634     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10637     doc.ClearSelection2 True
10638     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10639     Set feature = InsertComponent("P01a", "block", transform, True)
10640     Remember "0", feature
10641     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10644     doc.ClearSelection2 True
10645     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10646     Set feature = InsertComponent("P02a", "ring", transform, False)
10647     Remember "1", feature
10648     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10651     doc.ClearSelection2 True
10652     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10654     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10656     doc.GraphicsRedraw2
10657     Set feature = lastFeature
10658     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10665     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10668     doc.ClearSelection2 True
10669     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10670     Set feature = InsertComponent("P01a", "block", transform, True)
10671     Remember "0", feature
10672     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10675     doc.ClearSelection2 True
10676     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10677     Set feature = InsertComponent("P02a", "ring", transform, False)
10678     Remember "1", feature
10679     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10682     doc.ClearSelection2 True
10683     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10685     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10687     doc.GraphicsRedraw2
10688     Set feature = lastFeature
10689     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10696     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10699     doc.ClearSelection2 True
10700     StartSketch "XZ", Nothing, 0.0#
10701     p = LocalPoint(0.0#, 0.0#, 0.0#)
10702     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
10703     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10705     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10706     EndEntity
10707     Require segment, "Sketch entity creation failed"
10708     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10710     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10712     doc.SketchManager.InsertSketch True
10713     Set feature = NewestFeature()
10714     Remember "axis_circle", feature
10715     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10718     doc.ClearSelection2 True
10719     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10720     Remember "curve", feature
10721     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10724     doc.ClearSelection2 True
10725     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10726     Remember "profile_plane", feature
10727     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10728     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10730     doc.ClearSelection2 True
10731     StartSketchOnFeature Ref("profile_plane")
10732     VerifyProfilePlane
10733     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10734     ProfileCentre p
10735     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
10736     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10738     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10739     EndEntity
10740     Require segment, "Sketch entity creation failed"
10741     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10742     PierceCircle segment, Ref("curve")
10743     profileCircleRadius = 0.001#
10744     DiagCircleCentre segment
10745     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10747     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10749     doc.SketchManager.InsertSketch True
10750     Set feature = NewestFeature()
10751     Remember "profile", feature
10752     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10755     doc.ClearSelection2 True
10756     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10757     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10764     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10765     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10767     doc.ClearSelection2 True
10768     StartSketch "XZ", Nothing, 0.0#
10769     p = LocalPoint(0.0#, 0.0#, 0.0#)
10770     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
10771     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10773     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10774     EndEntity
10775     Require segment, "Sketch entity creation failed"
10776     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10778     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10780     doc.SketchManager.InsertSketch True
10781     Set feature = NewestFeature()
10782     Remember "axis_circle", feature
10783     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10786     doc.ClearSelection2 True
10787     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10788     Remember "curve", feature
10789     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10792     doc.ClearSelection2 True
10793     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10794     Remember "profile_plane", feature
10795     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10798     doc.ClearSelection2 True
10799     StartSketchOnFeature Ref("profile_plane")
10800     VerifyProfilePlane
10801     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10802     ProfileCentre p
10803     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
10804     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10806     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10807     EndEntity
10808     Require segment, "Sketch entity creation failed"
10809     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10810     PierceCircle segment, Ref("curve")
10811     profileCircleRadius = 0.001#
10812     DiagCircleCentre segment
10813     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10815     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10817     doc.SketchManager.InsertSketch True
10818     Set feature = NewestFeature()
10819     Remember "profile", feature
10820     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10823     doc.ClearSelection2 True
10824     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10825     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10832     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10835     doc.ClearSelection2 True
10836     StartSketch "XZ", Nothing, 0.0#
10837     p = LocalPoint(0.0#, 0.0#, 0.0#)
10838     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
10839     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10841     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10842     EndEntity
10843     Require segment, "Sketch entity creation failed"
10844     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10848     doc.SketchManager.InsertSketch True
10849     Set feature = NewestFeature()
10850     Remember "axis_circle", feature
10851     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10854     doc.ClearSelection2 True
10855     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10856     Remember "curve", feature
10857     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10860     doc.ClearSelection2 True
10861     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10862     Remember "profile_plane", feature
10863     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10866     doc.ClearSelection2 True
10867     StartSketchOnFeature Ref("profile_plane")
10868     VerifyProfilePlane
10869     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10870     ProfileCentre p
10871     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
10872     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10874     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10875     EndEntity
10876     Require segment, "Sketch entity creation failed"
10877     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10878     PierceCircle segment, Ref("curve")
10879     profileCircleRadius = 0.001#
10880     DiagCircleCentre segment
10881     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10883     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10885     doc.SketchManager.InsertSketch True
10886     Set feature = NewestFeature()
10887     Remember "profile", feature
10888     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10891     doc.ClearSelection2 True
10892     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10893     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10900     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10903     doc.ClearSelection2 True
10904     StartSketch "XZ", Nothing, 0.0#
10905     p = LocalPoint(0.0#, 0.0#, 0.0#)
10906     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
10907     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10909     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10910     EndEntity
10911     Require segment, "Sketch entity creation failed"
10912     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10914     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10916     doc.SketchManager.InsertSketch True
10917     Set feature = NewestFeature()
10918     Remember "axis_circle", feature
10919     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10922     doc.ClearSelection2 True
10923     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10924     Remember "curve", feature
10925     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10928     doc.ClearSelection2 True
10929     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10930     Remember "profile_plane", feature
10931     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10934     doc.ClearSelection2 True
10935     StartSketchOnFeature Ref("profile_plane")
10936     VerifyProfilePlane
10937     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10938     ProfileCentre p
10939     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
10940     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10942     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10943     EndEntity
10944     Require segment, "Sketch entity creation failed"
10945     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10946     PierceCircle segment, Ref("curve")
10947     profileCircleRadius = 0.001#
10948     DiagCircleCentre segment
10949     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10951     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10953     doc.SketchManager.InsertSketch True
10954     Set feature = NewestFeature()
10955     Remember "profile", feature
10956     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10959     doc.ClearSelection2 True
10960     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10961     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10968     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10971     doc.ClearSelection2 True
10972     StartSketch "XZ", Nothing, 0.0#
10973     p = LocalPoint(0.0#, 0.0#, 0.0#)
10974     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
10975     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10977     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10978     EndEntity
10979     Require segment, "Sketch entity creation failed"
10980     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10982     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10984     doc.SketchManager.InsertSketch True
10985     Set feature = NewestFeature()
10986     Remember "axis_circle", feature
10987     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10990     doc.ClearSelection2 True
10991     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10992     Remember "curve", feature
10993     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10996     doc.ClearSelection2 True
10997     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10998     Remember "profile_plane", feature
10999     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11002     doc.ClearSelection2 True
11003     StartSketchOnFeature Ref("profile_plane")
11004     VerifyProfilePlane
11005     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11006     ProfileCentre p
11007     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
11008     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11010     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11011     EndEntity
11012     Require segment, "Sketch entity creation failed"
11013     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11014     PierceCircle segment, Ref("curve")
11015     profileCircleRadius = 0.001#
11016     DiagCircleCentre segment
11017     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11019     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11021     doc.SketchManager.InsertSketch True
11022     Set feature = NewestFeature()
11023     Remember "profile", feature
11024     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11027     doc.ClearSelection2 True
11028     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11029     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11036     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11039     doc.ClearSelection2 True
11040     StartSketch "XZ", Nothing, 0.0#
11041     p = LocalPoint(0.0#, 0.0#, 0.0#)
11042     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
11043     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11045     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11046     EndEntity
11047     Require segment, "Sketch entity creation failed"
11048     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11052     doc.SketchManager.InsertSketch True
11053     Set feature = NewestFeature()
11054     Remember "axis_circle", feature
11055     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11058     doc.ClearSelection2 True
11059     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
11060     Remember "curve", feature
11061     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11064     doc.ClearSelection2 True
11065     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11066     Remember "profile_plane", feature
11067     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11070     doc.ClearSelection2 True
11071     StartSketchOnFeature Ref("profile_plane")
11072     VerifyProfilePlane
11073     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11074     ProfileCentre p
11075     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
11076     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11078     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11079     EndEntity
11080     Require segment, "Sketch entity creation failed"
11081     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11082     PierceCircle segment, Ref("curve")
11083     profileCircleRadius = 0.001#
11084     DiagCircleCentre segment
11085     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11087     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11089     doc.SketchManager.InsertSketch True
11090     Set feature = NewestFeature()
11091     Remember "profile", feature
11092     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11095     doc.ClearSelection2 True
11096     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11097     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11104     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11107     doc.ClearSelection2 True
11108     StartSketch "XZ", Nothing, 0.0#
11109     p = LocalPoint(0.0#, 0.0#, 0.0#)
11110     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
11111     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11113     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11114     EndEntity
11115     Require segment, "Sketch entity creation failed"
11116     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11118     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11120     doc.SketchManager.InsertSketch True
11121     Set feature = NewestFeature()
11122     Remember "axis_circle", feature
11123     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
11124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11126     doc.ClearSelection2 True
11127     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
11128     Remember "curve", feature
11129     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11132     doc.ClearSelection2 True
11133     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11134     Remember "profile_plane", feature
11135     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11138     doc.ClearSelection2 True
11139     StartSketchOnFeature Ref("profile_plane")
11140     VerifyProfilePlane
11141     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11142     ProfileCentre p
11143     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
11144     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11146     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11147     EndEntity
11148     Require segment, "Sketch entity creation failed"
11149     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11150     PierceCircle segment, Ref("curve")
11151     profileCircleRadius = 0.001#
11152     DiagCircleCentre segment
11153     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11155     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11157     doc.SketchManager.InsertSketch True
11158     Set feature = NewestFeature()
11159     Remember "profile", feature
11160     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11163     doc.ClearSelection2 True
11164     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11165     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11172     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11175     doc.ClearSelection2 True
11176     StartSketch "XZ", Nothing, 0.0#
11177     p = LocalPoint(0.0#, 0.0#, 0.0#)
11178     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.01#))
11179     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11181     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11182     EndEntity
11183     Require segment, "Sketch entity creation failed"
11184     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11186     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11188     doc.SketchManager.InsertSketch True
11189     Set feature = NewestFeature()
11190     Remember "axis_circle", feature
11191     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11194     doc.ClearSelection2 True
11195     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
11196     Remember "curve", feature
11197     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11200     doc.ClearSelection2 True
11201     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11202     Remember "profile_plane", feature
11203     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11206     doc.ClearSelection2 True
11207     StartSketchOnFeature Ref("profile_plane")
11208     VerifyProfilePlane
11209     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11210     ProfileCentre p
11211     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), 0.001#))
11212     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11214     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11215     EndEntity
11216     Require segment, "Sketch entity creation failed"
11217     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11218     PierceCircle segment, Ref("curve")
11219     profileCircleRadius = 0.001#
11220     DiagCircleCentre segment
11221     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11223     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11225     doc.SketchManager.InsertSketch True
11226     Set feature = NewestFeature()
11227     Remember "profile", feature
11228     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11231     doc.ClearSelection2 True
11232     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11233     Remember "4", feature
End Sub

Private Sub Build106()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11242     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11245     doc.ClearSelection2 True
11246     StartSketch "XZ", Nothing, 0.0#
11247     p = LocalPoint(0.0#, 0.0#, 0.0#)
11248     q = LocalPoint(0.04#, 0.0#, 0.0#)
11249     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11250     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11252     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11253     EndEntity
11254     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11256     segment.ConstructionGeometry = False
11257     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11258     p = LocalPoint(0.04#, 0.0#, 0.0#)
11259     q = LocalPoint(0.04#, 0.0#, 0.005#)
11260     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11261     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11263     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11264     EndEntity
11265     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11267     segment.ConstructionGeometry = False
11268     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11269     p = LocalPoint(0.04#, 0.0#, 0.005#)
11270     q = LocalPoint(0.005#, 0.0#, 0.005#)
11271     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11272     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11274     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11275     EndEntity
11276     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11278     segment.ConstructionGeometry = False
11279     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11280     p = LocalPoint(0.005#, 0.0#, 0.005#)
11281     q = LocalPoint(0.005#, 0.0#, 0.03#)
11282     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11283     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11285     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11286     EndEntity
11287     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11289     segment.ConstructionGeometry = False
11290     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11291     p = LocalPoint(0.005#, 0.0#, 0.03#)
11292     q = LocalPoint(0.0#, 0.0#, 0.03#)
11293     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11294     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11296     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11297     EndEntity
11298     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11300     segment.ConstructionGeometry = False
11301     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11302     p = LocalPoint(0.0#, 0.0#, 0.03#)
11303     q = LocalPoint(0.0#, 0.0#, 0.0#)
11304     callInputs = "coordinates(m)=" & NumberList(Array(p(0), p(1), p(2), q(0), q(1), q(2)))
11305     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11307     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11308     EndEntity
11309     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11311     segment.ConstructionGeometry = False
11312     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11316     doc.SketchManager.InsertSketch True
11317     Set feature = NewestFeature()
11318     Remember "0", feature
11319     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11322     doc.ClearSelection2 True
11323     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11325     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11327     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11328     Remember "1", feature
11329     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11332     doc.ClearSelection2 True
11333     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11334     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11336     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11337     Remember "2", feature
End Sub

Private Sub Build107()
    Dim feature As Object
11342     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11345     doc.ClearSelection2 True
11346     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11347     Set feature = doc
11348     Remember "0", feature
End Sub
