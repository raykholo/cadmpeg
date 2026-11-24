Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.24.1 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.24.1"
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
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
934     If swMajor < 34 And Not always Then Exit Sub
935     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
936     mitigations(itemName) = mitigations(itemName) + 1
937     If primaryFailed Then
938         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
939         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
940         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
946     For Each itemName In mitigations.Keys
947         If Len(entries) > 0 Then entries = entries & " "
948         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
949         If primaryFailures.Exists(itemName) Then
950             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
953     If Len(entries) = 0 Then entries = "none"
954     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
959     For Each itemName In mitigations.Keys
960         If Len(entries) > 0 Then entries = entries & ","
961         counts = "{""count"":" & CStr(mitigations(itemName))
962         If primaryFailures.Exists(itemName) Then
963             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
965         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
967     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
972     channel = FreeFile
973     Open folder & "\FixtureBuilder.log" For Append As #channel
974     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
977     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
982     Set fs = CreateObject("Scripting.FileSystemObject")
983     If Len(tried) > 0 Then tried = tried & "; "
984     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
986     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
993     Set fs = CreateObject("Scripting.FileSystemObject")
994     Select Case kind
        Case "part"
996             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
998             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1000             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1002     If Len(override) > 0 Then
1003         candidate = TryTemplate(override, tried)
1004         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1007     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1008     If Len(defaultTemplate) > 0 Then
1009         candidate = TryTemplate(defaultTemplate, tried)
1010         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1013     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
1015     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
1017     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1019     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1021     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1023     extension = fs.GetExtensionName(filename)
1024     For Each folder In Split(folders, ";")
1025         folder = Trim$(CStr(folder))
1026         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1028             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1029             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1031             match = fs.BuildPath(folder, "*." & extension)
1032             If Len(tried) > 0 Then tried = tried & "; "
1033             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1035             If fs.FolderExists(folder) Then
1036                 match = Dir$(match)
1037                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1039                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1040                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1041                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1046     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1050     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1056     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1057     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1063     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1065     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1067     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1069     Set manager = doc.Extension.CustomPropertyManager("")
1070     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1072         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1074         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1077     configs = doc.GetConfigurationNames()
1078     If Not IsEmpty(configs) Then
1079         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1081             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1082             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1084                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1086                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1094     text = Replace(text, "\", "\\")
1095     text = Replace(text, Chr$(34), "\" & Chr$(34))
1096     text = Replace(text, vbCr, "\r")
1097     text = Replace(text, vbLf, "\n")
1098     text = Replace(text, vbTab, "\t")
1099     For code = 0 To 31
1100         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1102     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1107     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1108     Set regex = CreateObject("VBScript.RegExp")
1109     regex.Global = True
1110     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1111     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1116     Set stream = CreateObject("ADODB.Stream")
1117     stream.Type = 2
1118     stream.Charset = "utf-8"
1119     stream.Open
1120     stream.WriteText text
1121     stream.Position = 0
1122     stream.Type = 1
1123     stream.Position = 3
1124     Set binaryStream = CreateObject("ADODB.Stream")
1125     binaryStream.Type = 1
1126     binaryStream.Open
1127     stream.CopyTo binaryStream
1128     binaryStream.SaveToFile path, 2
1129     binaryStream.Close
1130     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1134     If itemName = "last" Then
1135         Set Ref = lastFeature
    Else
1137         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1142     Require feature, "Feature API returned no feature"
1143     Set lastFeature = feature
1144     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1146     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1150     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1154     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1160     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1162     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1164     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1167     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1169     If TypeOf entity Is SldWorks.SketchSegment Then
1170         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1172         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1174         Set topology = entity
1175         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1179             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1180             selected = TryTopologySelect(topology, appendSelection, data)
1181             afterSelect = before
1182             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1184                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1185                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1186                 If Select4Grew(appendSelection, before, afterSelect) Then
1187                     RecordMitigation "select4-false-but-selected", True
1188                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1189                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1194             selected = topology.Select4(appendSelection, data)
        End If
1196         If Not selected Then
1197             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1198             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1200             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1201                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1203             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1211     If appendSelection Then
1212         Select4Grew = (after = before + 1)
    Else
1214         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1223     If Not appendSelection Then Exit Function
1224     RecordMitigation "multiselect2-append-count", True
1225     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1226     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1227     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1228     If after <> before + 1 Then Exit Function
1229     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1230     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1236     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1237     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1238     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1239     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1246     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1248     bodies = PartDocument(doc).GetBodies2(0, False)
1249     If Not IsEmpty(bodies) Then
1250         For Each body In bodies
1251             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1253                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1256                 entities = body.GetEdges()
            End If
1258             If Not IsEmpty(entities) Then
1259                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1261                     closeFlag = entity.GetClosestPointOn(x, y, z)
1262                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1263                     matches = False
1264                     If distance <= 0.0000001 ^ 2 Then
1265                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1267                             normal = entity.Normal
1268                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1271                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1273                             tangent = curve.Evaluate2(closeFlag(3), 1)
1274                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1275                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1278                     If matches Then
1279                         count = count + 1
1280                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1286     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1292     doc.ClearSelection2 True
1293     If Not face Is Nothing Then
1294         sketchPlane = "face"
1295         Pick face, False, 0
    Else
1297         sketchPlane = plane
1298         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1300         Set feature = doc.FirstFeature()
1301         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1303             If feature.GetTypeName2() = "RefPlane" Then
1304                 If count = wanted Then Exit Do
1305                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1308             Set feature = feature.GetNextFeature()
        Loop
1310         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1312         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1313         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1315             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1316             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1318             doc.ClearSelection2 True
1319             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1321             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1325     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1327     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1332     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1334     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1335     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1336     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1338     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1340     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1341     Require active, "Assembly activation failed"
1342     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1344     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1345     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1347     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1348     Set components(itemName) = component
1349     Ground component, grounded
1350     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1355     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1357     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1358     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1360         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1363         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1369     Set assemblyDoc = doc
1370     On Error GoTo Failed
1371     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1373     Set doc = component.GetModelDoc2()
1374     Require doc, "Component model is not loaded"
1375     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1376     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1378     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1379     Require ComponentGeom, "Component entity mapping failed"
1380     Exit Function
Failed:
1382     message = "(line " & CStr(Erl) & "): " & Err.Description
1383     Set doc = assemblyDoc
1384     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1392     If Left$(probeCandidate, 4) <> "face" Then
1393         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1394         Exit Function
    End If
1396     Set assemblyDoc = doc
1397     On Error GoTo Failed
1398     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1400     Set doc = component.GetModelDoc2()
1401     Require doc, "Component model is not loaded"
1402     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1403     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1405     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1407     faces = edge.GetTwoAdjacentFaces2()
1408     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1409     For i = LBound(faces) To UBound(faces)
1410         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1412         normal = face.Normal
1413         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1415         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1416             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1417             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1419                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1420                 Exit For
            End If
        End If
    Next i
1424     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1425     Exit Function
Failed:
1427     message = "(line " & CStr(Erl) & "): " & Err.Description
1428     Set doc = assemblyDoc
1429     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1434     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1438     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1444     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1445     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1449         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1451         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1452         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1453         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1454         upper = 0#
1455         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1457         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1458         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1461     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1462     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1472     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1474     bodies = PartDocument(doc).GetBodies2(0, False)
1475     If Not IsEmpty(bodies) Then
1476         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1478             entities = body.GetFaces()
1479             If Not IsEmpty(entities) Then
1480                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1482                     closeFlag = entity.GetClosestPointOn(x, y, z)
1483                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1485                         Set surface = entity.GetSurface()
1486                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1488                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1490                                 params = surface.CylinderParams
1491                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1492                                 If length > 0 Then
1493                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1494                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1495                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1496                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1497                                     If size > 0.000000001 Then
1498                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1499                                             count = count + 1
1500                                             Set CylinderFace = entity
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
1511     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1516     Set assemblyDoc = doc
1517     On Error GoTo Failed
1518     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1520     Set doc = component.GetModelDoc2()
1521     Require doc, "Component model is not loaded"
1522     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1523     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1525     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1526     Require ComponentCylinderGeom, "Component entity mapping failed"
1527     Exit Function
Failed:
1529     message = "(line " & CStr(Erl) & "): " & Err.Description
1530     Set doc = assemblyDoc
1531     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1540     box = component.GetBox(False, False)
1541     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1542     If nx <> 0 Then
1543         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1545         index = 1: sign = ny: plane = py
    Else
1547         index = 2: sign = nz: plane = pz
    End If
1549     a = sign * (box(index) - plane)
1550     b = sign * (box(index + 3) - plane)
1551     low = a: high = b
1552     If b < a Then
1553         low = b: high = a
    End If
1555     centre = (low + high) / 2
1556     If wantOutside Then
1557         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1559         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1561     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1568     Set surface = entity.GetSurface()
1569     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1571     params = surface.CylinderParams
1572     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1573     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1578     For Each item In values
1579         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1585     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1587     For Each key In components.Keys
1588         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1590         map(CStr(key)) = CStr(component.Name2)
    Next key
1592     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1603     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1604         RecordMitigation "showconfiguration-already-active", False, True
1605         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1608     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1610     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1611     If nowActive = configName Then
1612         If Not shown Then
1613             RecordMitigation "showconfiguration-false-but-active", True, True
1614             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1616         Exit Sub
    End If
1618     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1627     Set configManager = doc.ConfigurationManager
1628     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1630     existing = doc.GetConfigurationNames()
1631     If Not IsEmpty(existing) Then
1632         For Each item In existing
1633             If Len(names) > 0 Then names = names & ", "
1634             names = names & CStr(item)
1635             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1639     Set config = configManager.ActiveConfiguration
1640     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1642     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1645     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1646     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1648     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1650     If config.Name <> configName Then
1651         RecordMitigation "configuration-activate-after-add", True, True
1652         ActivateConfiguration doc, configName, "the new configuration"
1653         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1655     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1658         instance = CStr(components(CStr(item)).Name2)
1659         statuses = ""
1660         For attempt = 0 To 1
1661             If attempt = 1 Then
1662                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1664                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1667             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1669             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1670             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1671             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1673             status = component.SetSuppression2(0)
1674             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1675             If status = swSuppressionChangeOk Then
1676                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1677                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1678                 Exit For
            End If
        Next attempt
1681         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1683     wanted = master
1684     If requestedActive <> "master" Then wanted = configName
1685     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1687     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1689     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1690     Set entry = CreateObject("Scripting.Dictionary")
1691     entry("kind") = "configuration"
1692     entry("master") = master
1693     entry("name") = configName
1694     entry("active") = wanted
1695     entry("targets") = targets
1696     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1698     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1706     Set configManager = doc.ConfigurationManager
1707     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1709     Set config = configManager.ActiveConfiguration
1710     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1712     states = config.GetDisplayStates()
1713     If Not IsEmpty(states) Then
1714         For Each item In states
1715             If Len(names) > 0 Then names = names & ", "
1716             names = names & CStr(item)
1717             defaultState = CStr(item)
1718             count = count + 1
        Next item
    End If
1721     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1722     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1724     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1726     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1727     For Each item In targets
1728         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1730         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1732         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1734             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1736             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1738             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1739             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1742     wanted = defaultState
1743     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1745     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1746     Set entry = CreateObject("Scripting.Dictionary")
1747     entry("kind") = "display_state"
1748     entry("default") = defaultState
1749     entry("name") = stateName
1750     entry("active") = wanted
1751     entry("targets") = targets
1752     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1754     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1759     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1761     everyComponent = AssemblyDocument(model).GetComponents(True)
1762     If Not IsEmpty(everyComponent) Then
1763         For Each item In everyComponent
1764             Set component = item
    stepLabel = currentIdentity & ": Name2"
1766             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1769     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1777     existing = model.GetConfigurationNames()
1778     For Each item In existing
1779         If Len(names) > 0 Then names = names & ", "
1780         names = names & CStr(item)
1781         count = count + 1
1782         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1784     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1786     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1788     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1790     active = config.Name
1791     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1792     Set instanceMap = entry("components")
1793     For Each item In existing
1794         ActivateConfiguration model, CStr(item), "saved configuration"
1795         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1797         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1799             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1800             Set component = parts(CStr(instanceMap(label)))
1801             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1803             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1806     ActivateConfiguration model, active, "saved configuration (reactivating)"
1807     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1812     Set parts = SavedComponents(model)
1813     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1815     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1817         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1818         Set component = parts(CStr(instanceMap(label)))
1819         expected = swComponentVisible
1820         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1822         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1830     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1832     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1834     states = config.GetDisplayStates()
1835     For Each item In states
1836         If Len(names) > 0 Then names = names & ", "
1837         names = names & CStr(item)
1838         count = count + 1
1839         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1841     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1843     CheckVisibility model, entry, CStr(entry("active"))
1844     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1846         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1847         CheckVisibility model, entry, CStr(item)
    Next item
1849     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1856     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1857     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1858     Require model, "The saved assembly could not be reopened to read its states back"
1859     On Error GoTo Failed
1860     For Each entry In stateChecks
1861         If Len(report) > 0 Then report = report & "; "
1862         If CStr(entry("kind")) = "configuration" Then
1863             report = report & ReadBackConfiguration(model, entry)
        Else
1865             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1869     app.CloseDoc model.GetTitle()
1870     CheckSavedStates = "saved file read back: " & report
1871     Exit Function
Failed:
1873     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1875     app.CloseDoc model.GetTitle()
1876     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1881     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1883     Set feature = doc.FirstFeature()
1884     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1886         If feature.GetTypeName2() = "RefPlane" Then
1887             If count = wanted Then Exit Do
1888             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1891         Set feature = feature.GetNextFeature()
    Loop
1893     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1895     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1897     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1898     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1900         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1901         Require feature, "Reference plane failed"
1902         Set feature = NewestFeature()
    End If
1904     Require feature, "Reference plane failed"
1905     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1911     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1913     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1915     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1916     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1918     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1920     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1922     doc.ClearSelection2 True
1923     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1925     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1926     Set WorldAxis = NewestFeature()
1927     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1933     Set vertex = edge.GetStartVertex()
1934     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1936     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1938     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1939     For i = 0 To 1
1940         Set vertex = vertices(i)
1941         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1943         point = vertex.GetPoint()
1944         If PointDistance(point, startPoint) <= 0.0000001 Then
1945             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1947             radii(i) = endRadius
        Else
1949             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1952     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1953     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1957     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1963     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1964     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1966     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1971     ReDim result(LBound(values) To UBound(values))
1972     For i = LBound(values) To UBound(values)
1973         result(i) = CDbl(values(i))
    Next i
1975     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1980     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1982     Set point = app.GetMathUtility().CreatePoint(coordinates)
1983     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1985     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1987     Set point = point.MultiplyTransform(sketchTransform)
1988     Require point, "Math point transform failed"
1989     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1992         values = point.ArrayData
1993         RecordMitigation "arraydata-copy-always"
1994         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1995             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1997             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
2001         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2012     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2013     matrix = TransformValues(sketchTransform)
2014     If Not MatrixUsable(matrix) Then Exit Function
2015     localValues = MatrixPoint(matrix, x, y, z)
2016     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
2017     RecordMitigation "localpoint-arraydata-mismatch"
2018     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2021     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2030     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2031     If planar Then
2032         mapped = PlaneMap(x, y, z)
2033         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2034             RecoverLocalPoint = mapped
2035             Exit Function
        End If
    End If
2038     RecordMitigation "localpoint-zero-detected"
2039     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2040     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2041     If Not matrixLogged Then
2042         If IsArray(matrix) Then
2043             note = note & " matrix=" & NumberList(matrix)
        Else
2045             note = note & " matrix=unavailable"
        End If
2047         matrixLogged = True
    End If
2049     If MatrixUsable(matrix) Then
2050         localValues = MatrixPoint(matrix, x, y, z)
2051         If planar Then
2052             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2053                 RecordMitigation "localpoint-matrix-mismatch"
2054                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2055                 localValues = Empty
            End If
        End If
2058         If IsArray(localValues) Then
2059             RecordMitigation "localpoint-matrix"
2060             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2061             RecoverLocalPoint = localValues
2062             Exit Function
        End If
    End If
2065     If planar Then
2066         RecordMitigation "localpoint-planemap"
2067         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2068         RecoverLocalPoint = mapped
2069         Exit Function
    End If
2071     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2072     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2078     On Error GoTo Failed
2079     TransformValues = sketchTransform.ArrayData
2080     Exit Function
Failed:
2082     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2088     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2098     If Not IsArray(matrix) Then Exit Function
2099     first = LBound(matrix)
2100     If UBound(matrix) - first < 12 Then Exit Function
2101     For i = 0 To 12
2102         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2104     For i = 0 To 2
2105         For j = 0 To 2
2106             dot = 0#
2107             For k = 0 To 2
2108                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2110             expected = 0#
2111             If i = j Then expected = 1#
2112             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2115     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2121     first = LBound(matrix)
2122     scaleFactor = CDbl(matrix(first + 12))
2123     For j = 0 To 2
2124         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2126     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2131     For i = LBound(values) To UBound(values)
2132         If i > LBound(values) Then text = text & ","
2133         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2135     NumberList = text
End Function

Private Sub BeginEntity()
2139     If swMajor < 34 Then Exit Sub
2140     oldAddToDB = doc.SketchManager.AddToDB
2141     entityModeSaved = True
2142     doc.SketchManager.AddToDB = True
2143     RecordMitigation "addtodb-always"
2144     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2148     If Not entityModeSaved Then Exit Sub
2149     doc.SketchManager.AddToDB = oldAddToDB
2150     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2156     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2158     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2160     Set display = doc.AddDimension2(x, y, z)
2161     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2163     Set value = display.GetDimension2(0)
2164     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2166     value.SystemValue = size
2167     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2174     Set equations = doc.GetEquationMgr()
2175     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2177     index = equations.Add2(equations.GetCount(), text, True)
2178     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2184     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2186     text = """" & target.FullName & """ = " & rightSide
2187     AddEquation text
2188     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2189     Set drivenDimensions(drivenCount) = target
2190     drivenExpected(drivenCount) = expected
2191     drivenLabels(drivenCount) = label & ": " & text
2192     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2197     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2199         measured = drivenDimensions(i).SystemValue
2200         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2208     Set feature = doc.FeatureByPositionReverse(0)
2209     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2211         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2213     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2219     Set feature = doc.FirstFeature()
2220     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2222         If feature.GetTypeName2() = wanted Then
2223             Set FindFeature = feature
2224             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2227         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2233     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2234     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
2241     On Error Resume Next
    stepLabel = currentIdentity & ": CreateMassProperty2" & " " & apiInputs & " " & callInputs
2243     Set massProperty = doc.Extension.CreateMassProperty2()
2244     If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": UseSystemUnits"
2246     massProperty.UseSystemUnits = True
2247     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": AccuracyLevel"
2249     massProperty.AccuracyLevel = 2
2250     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": IncludeHiddenBodiesOrComponents"
2252     massProperty.IncludeHiddenBodiesOrComponents = True
2253     Err.Clear
    stepLabel = currentIdentity & ": Recalculate"
2255     massProperty.Recalculate
2256     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": Volume"
2258     value = CDbl(massProperty.Volume) * 1000000000#
2259     If Err.Number <> 0 Then GoTo Finish
2260     If value > 0 Then AccurateVolume = value
Finish:
2262     If Err.Number <> 0 Then failure = CleanError(Err.Description)
2263     Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
2269     bodies = SolidBodies()
2270     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2272         properties = body.GetMassProperties(1#)
2273         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2275     volumeBodySum = total * 1000000000#
2276     accurate = AccurateVolume(failure)
2277     volumeFailure = failure
2278     If accurate > 0 Then
2279         volumeRoute = "IMassProperty2.AccuracyLevel=2"
2280         MeasuredVolume = accurate
    Else
2282         volumeRoute = "body-sum"
2283         MeasuredVolume = volumeBodySum
    End If
2285     volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2291     bodies = SolidBodies()
2292     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2294         properties = body.GetMassProperties(1#)
2295         total = total + CDbl(properties(LBound(properties) + 3))
2296         For i = 0 To 2
2297             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2300     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2301     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2308     direction(axisIndex) = side
2309     bodies = SolidBodies()
2310     first = True
2311     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2313         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2314         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2319         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2320         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2326     measured = MeasuredVolume()
2327     tolerance = 0.0001 * Abs(expected)
2328     If tolerance < 0.05 Then tolerance = 0.05
2329     AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
2330     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2331     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2336     measured = MeasuredExtreme(axisIndex, side)
2337     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2338     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2339     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2344     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2345     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2346     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
    Dim flangeFeature As Object, flangeData As Object
2352     Set feature = FindFeature("SheetMetal")
2353     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2355     Set sheetData = feature.GetDefinition()
2356     Require sheetData, "Sheet-Metal feature data unavailable"
    ' S02j: an Edge-Flange with its own bend radius / bend allowance is what the portal reads, so it is what is checked.
2358     Set flangeFeature = FindFeature("EdgeFlange")
    stepLabel = currentIdentity & ": GetDefinition"
2360     If Not flangeFeature Is Nothing Then Set flangeData = flangeFeature.GetDefinition()
2361     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius"
    stepLabel = currentIdentity & ": BendRadius"
2365             measured = sheetData.BendRadius * 1000#
2366             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2368                 If Not flangeData.UseDefaultBendRadius Then measured = flangeData.BendRadius * 1000#
            End If
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2372             Set allowance = sheetData.GetCustomBendAllowance()
2373             If Not flangeData Is Nothing Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2375                 If Not flangeData.UseDefaultBendAllowance Then Set allowance = flangeData.GetCustomBendAllowance()
            End If
2377             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2379             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2381             measured = allowance.KFactor
    End Select
2383     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2384     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2388     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2389     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2395     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2397         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2398         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2400         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2402         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2405     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2407     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2408     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2418     baseRoute = ""
2419     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2420     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2421     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2423     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2424     If Not feature Is Nothing Then
2425         baseRoute = "insert"
2426         Set BaseFlangeFeature = feature
2427         Exit Function
    End If
2429     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2433     RecordMitigation "baseflange-doc-example", True, True
2434     PrepareBaseFlange profileFeature, kFactor, False
2435     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2437     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2438     If Not feature Is Nothing Then
2439         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2441         Set sheet = FindFeature("SheetMetal")
2442         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2444         Set sheetData = sheet.GetDefinition()
2445         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2447         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2449         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2451         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2453         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2455         sheetData.ReleaseSelectionAccess
2456         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2457         baseRoute = "insert"
2458         Set BaseFlangeFeature = feature
2459         Exit Function
    End If
2461     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2463     RecordMitigation "baseflange-featuredata", True, True
2464     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2465     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2467     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2468     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2470     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2472     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2475     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2477         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2479         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2482         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2485     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2487     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2489     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2491     Set feature = doc.FeatureManager.CreateFeature(baseData)
2492     If Not feature Is Nothing Then
2493         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2494         baseRoute = "featuredata"
2495         Set BaseFlangeFeature = feature
2496         Exit Function
    End If
2498     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2499     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2505     Set flange = FindFeature("SMBaseFlange")
2506     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2508     Set baseFlangeData = flange.GetDefinition()
2509     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2511     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2512     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2514         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2516         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2519         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2521         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2524     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2526     baseFlangeData.ReleaseSelectionAccess
2527     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2528     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2533     near = MeasuredExtreme(axisIndex, -side)
2534     far = MeasuredExtreme(axisIndex, side)
2535     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2536         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2538         BaseFlangeSide = "wrong"
    Else
2540         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2545     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2550     doc.EditUndo2 1
2551     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2560     Set profileFeature = lastFeature
2561     Require profileFeature, "Base flange profileFeature sketch missing"
2562     origin = planeOffset * 1000#
2563     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2565     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2566     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2567     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2568     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2570         RecordMitigation "baseflange-thicken-reverse", True, True
2571         BaseFlangeUndo
2572         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2573         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2574         If verdict = "ok" Then
2575             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2577             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2580             RecordMitigation "baseflange-reverse-direction", True, True
2581             BaseFlangeUndo
2582             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2583             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2584             If verdict = "ok" Then
2585                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2587                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2590                 RecordMitigation "baseflange-modify-reverse", True, True
2591                 BaseFlangeUndo
2592                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2593                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2594                 For Each member In Array("ReverseThickness", "ReverseDirection")
2595                     If verdict = "ok" Then Exit For
2596                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2597                     FlipBuiltBaseFlange CStr(member), tried
2598                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2599                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2600                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2601                         FlipBuiltBaseFlange CStr(member), tried
2602                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2605                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2606                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2610     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2611     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2620     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2622     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2623     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2625     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2627     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2629     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2631     Set profileSketch = doc.SketchManager.ActiveSketch
2632     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2634     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2635     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2636     If IsArray(spanStart) Then
2637         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2638         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2639         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2643         doc.ClearSelection2 True
2644         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2646         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2648         segments = profileSketch.GetSketchSegments()
2649         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2650         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2652         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2654         Set endPoint = profileLine.GetEndPoint2()
2655         Require startPoint, "Converted flange edge has no start point"
2656         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2658         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2660         pb = Array(endPoint.X, endPoint.Y, 0#)
2661         count = 4
    End If
2663     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2664     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2665     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2666     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2667     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2668     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2669     For i = 0 To count - 2
2670         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2671         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2673         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2674         EndEntity
2675         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2680     doc.SketchManager.InsertSketch True
2681     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal kFactor As Double) As Object
2685     Set flangeEdges(0) = edge
2686     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2687     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#, kFactor)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object, flangeAllowance As Object
2695     ReDim edges(count - 1)
2696     ReDim sketches(count - 1)
2697     For i = 0 To count - 1
2698         Set edges(i) = flangeEdges(i)
2699         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2702     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2703     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2704     edgeList = edges
2705     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2707     result = flangeData.AddEdges(edgeList, sketchList)
2708     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2710     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2712     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2714     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2716     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2718     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2720     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2722     flangeData.UseDefaultBendAllowance = (kFactor <= 0#)
2723     If kFactor > 0# Then
        ' S02j: the flange's own K-factor (ICustomBendAllowance, SetCustomBendAllowance: both in the 25.5.0 interop, SolidWorks 2017+).
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2726         Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
2727         Require flangeAllowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2729         flangeAllowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2731         flangeAllowance.KFactor = kFactor
    stepLabel = currentIdentity & ": SetCustomBendAllowance"
2733         flangeData.SetCustomBendAllowance flangeAllowance
    End If
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2736     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2738     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2740     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2741     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2743         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2745         flangeData.UseReliefRatio = (reliefMode = 1)
2746         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2748             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2751             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2753             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2757     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2758     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " k_factor=" & NumberList(Array(kFactor)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2760     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2761     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2763     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2764     If radius > 0# Or kFactor > 0# Then FlangeBendReadBack feature, radius, kFactor
2765     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2766         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2768     Set FlangeFeature = feature
End Function

Private Sub FlangeBendReadBack(ByVal feature As Object, ByVal radius As Double, ByVal kFactor As Double)
    ' S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck.
    Dim readData As Object, readAllowance As Object, readText As String, readFailures As String, readK As Double
    stepLabel = currentIdentity & ": GetDefinition"
2775     Set readData = feature.GetDefinition()
2776     Require readData, "Edge flange feature data unavailable for the bend read-back"
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2778     readText = "edge flange bend read-back: UseDefaultBendRadius=" & CStr(readData.UseDefaultBendRadius) & " BendRadius(mm)=" & NumberList(Array(readData.BendRadius * 1000#))
2779     If radius > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2781         If readData.UseDefaultBendRadius Or Abs(readData.BendRadius - radius) > 0.0000001 Then readFailures = readFailures & " bend radius " & NumberList(Array(readData.BendRadius * 1000#)) & " mm (default " & CStr(readData.UseDefaultBendRadius) & "), wanted " & NumberList(Array(radius * 1000#))
    End If
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2784     Set readAllowance = readData.GetCustomBendAllowance()
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2786     readText = readText & "; UseDefaultBendAllowance=" & CStr(readData.UseDefaultBendAllowance)
2787     If readAllowance Is Nothing Then
2788         readText = readText & " allowance=unavailable"
    Else
    stepLabel = currentIdentity & ": KFactor"
2791         readK = readAllowance.KFactor
    stepLabel = currentIdentity & ": Type"
2793         readText = readText & " allowance type=" & CStr(readAllowance.Type) & " KFactor=" & NumberList(Array(readK))
    End If
2795     If kFactor > 0# Then
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2797         If readData.UseDefaultBendAllowance Or readAllowance Is Nothing Then
2798             readFailures = readFailures & " K-factor from the default allowance, wanted " & NumberList(Array(kFactor))
        ElseIf readAllowance.Type <> swBendAllowanceKFactor Or Abs(readK - kFactor) > 0.000001 Then
    stepLabel = currentIdentity & ": Type"
2801             readFailures = readFailures & " K-factor " & NumberList(Array(readK)) & " type " & CStr(readAllowance.Type) & ", wanted " & NumberList(Array(kFactor))
        End If
    End If
2804     AppendLog currentFolder, currentIdentity, "option", 0, 0, readText
2805     If Len(readFailures) > 0 Then Err.Raise 5, , "The flange kept" & readFailures & ": " & readText
End Sub

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2811     If reliefType = swCornerCircularRelief Then
2812         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2814         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2816         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2818         kept = cornerItem.SlotLength
    Else
2820         Exit Sub
    End If
2822     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2829     lengthMode = probeCandidate
2830     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2831     MultiEdgeLength = height
2832     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2833     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2834     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2844     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2848     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2849     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2851     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2853     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2854     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2858         RecordMitigation "corner-relief-body-scope", True, True
2859         bodyList = SolidBodies()
2860         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2861         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2863         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2865         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2866         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2867         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2868         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2870         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2871         If reliefError = swCornerReliefError_InvalidBody Then
2872             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2874             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2875             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2877             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2879         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2881     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2882     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2883     For index = LBound(corners) To UBound(corners)
2884         Set cornerItem = corners(index)
2885         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2887             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2889             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2891             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2896     For index = LBound(corners) To UBound(corners)
2897         Set cornerItem = corners(index)
2898         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2901     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2902     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2903     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2913     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2915     b = edge.GetEndVertex().GetPoint()
2916     length = PointDistance(a, b)
2917     If kind = "width" Then
2918         If PointDistance(corner, b) < 0.000000001 Then
2919             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2921             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2923         startAt = firstValue: endAt = firstValue + secondValue
    Else
2925         k = 0
2926         For i = 1 To 2
2927             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2929         If b(k) < a(k) Then
2930             swap = a: a = b: b = swap
        End If
2932         startAt = firstValue: endAt = length - secondValue
    End If
2934     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2935     For i = 0 To 2
2936         unit(i) = (b(i) - a(i)) / length
2937         startPoint(i) = a(i) + unit(i) * startAt
2938         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2940     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2947     first = LBound(matrix)
2948     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2949     length = Sqr(du * du + dv * dv)
2950     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2951     nu = -dv / length: nv = du / length
2952     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2953     If component * side < 0 Then
2954         nu = -nu: nv = -nv: component = -component
    End If
2956     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2957     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2968     candidate = probeCandidate
2969     If Len(candidate) = 0 Then candidate = "reverse-false"
2970     reverseSide = (Right$(candidate, 12) = "reverse-true")
2971     before = MeasuredExtreme(hemAxis, 1)
2972     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2973     target(0) = x: target(1) = y: target(2) = z
2974     If Left$(candidate, 15) = "edge-other-face" Then
2975         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2978     doc.ClearSelection2 True
2979     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2980     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2982     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2983     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2985     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2986     after = MeasuredExtreme(hemAxis, 1)
2987     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2988     added = volumeAfter - volumeBefore
2989     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2990     If added < 0.001 Then
2991         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2992         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2994     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2995     middle = before - thickness * 1000# / 2#
2996     delta = centroid - middle
2997     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2998     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2999     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
3000     probeNote = noteText
3001     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
3006     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
3007     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
3008         RecordMitigation "hem-edge-at-flange-top", False, True
3009         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3014     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
3024     matrix = view.ModelToViewTransform.ArrayData
3025     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3026     first = LBound(matrix)
3027     For i = 0 To 5
3028         ones = 0
3029         zeros = 0
3030         For j = 0 To 2
3031             If i < 3 Then
3032                 value = CDbl(matrix(first + 3 * i + j))
            Else
3034                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3036             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3037             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3039         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3041     For i = 0 To 2
3042         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3049     first = LBound(matrix)
3050     For j = 0 To 2
3051         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3053     For i = 0 To 2
3054         For j = 0 To 2
3055             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3058     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3062     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3070     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3075     For i = 0 To 2
3076         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3078     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3084     stored = record(key)
3085     If convert = 0 Then
3086         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3088         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
3099     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
3101     matrix = view.ModelToViewTransform.ArrayData
3102     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
3104     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3105     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3106     Set found = New Collection
3107     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3109         Set curve = entity.GetCurve()
3110         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3112             If curve.IsLine() Then
3113                 Set record = CreateObject("Scripting.Dictionary")
3114                 record("kind") = "line"
3115                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3117                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3119                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3121                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3124                 parameters = curve.CircleParams
3125                 Set record = CreateObject("Scripting.Dictionary")
3126                 record("kind") = "circle"
3127                 Set record("entity") = entity
3128                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3130                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3135     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3136     chosen = -1
3137     For convert = 0 To 1
3138         ok = True
3139         For Each record In found
3140             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3141             If record("kind") = "line" Then
3142                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3145         If ok Then
3146             chosen = convert
3147             Exit For
        End If
    Next convert
3150     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3151     spaceName = IIf(chosen = 0, "model", "view")
3152     For Each record In found
3153         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3154         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3156     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3162     For Each record In records
3163         If record("kind") = "line" Then
3164             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3165                 Set PlanSingle = record
3166                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3175     For Each record In records
3176         If record("kind") = "circle" Then
3177             If NearFlat(record("a"), point) Then
3178                 Set PlanReference = record
3179                 Exit Function
            End If
        End If
    Next record
3183     For Each record In records
3184         If record("kind") = "line" Then
3185             a = record("a")
3186             b = record("b")
3187             runX = b(0) - a(0)
3188             runY = b(1) - a(1)
3189             size = Sqr(runX * runX + runY * runY)
3190             If size > 0.000000001 Then
3191                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3192                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3193                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3194                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3195                         Set PlanReference = record
3196                         Exit Function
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
3208     dx = second(0) - first(0)
3209     dy = second(1) - first(1)
3210     length = Sqr(dx * dx + dy * dy)
3211     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3212     Set lineRecord = PlanSingle(records, first, second)
3213     If Not lineRecord Is Nothing Then
3214         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3216         DimensionPlan.Add lineRecord
3217         Exit Function
    End If
3219     Set one = PlanReference(records, first, dx / length, dy / length)
3220     Set two = PlanReference(records, second, dx / length, dy / length)
3221     If one Is Nothing Or two Is Nothing Then Exit Function
3222     If one Is two Then Exit Function
3223     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3225     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3227     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3231     On Error GoTo Failed
3232     Pick entity, appendSelection, 0
3233     TryPick = True
3234     Exit Function
Failed:
3236     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3243     doc.ClearSelection2 True
3244     If source Is Nothing Then
3245         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3247         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3250         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3252         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3254         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3256     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3258     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3260     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3261         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3263         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3265         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3267         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3268         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3270     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3276     For Each record In plan
3277         If Len(kinds) > 0 Then kinds = kinds & "+"
3278         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3281     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3283     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3285     doc.ClearSelection2 True
3286     Set pickView = view
3287     i = 0
3288     For Each record In plan
3289         If Not TryPick(record("entity"), i > 0) Then
3290             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3292             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3293             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3295         i = i + 1
    Next record
3297     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3299     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3301     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3303     Set display = doc.AddDimension2(textX, textY, 0#)
3304     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3306     Set dimensionValue = display.GetDimension2(0)
3307     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3309     measured = dimensionValue.SystemValue / 0.001
3310     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3312     doc.ClearSelection2 True
3313     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3319     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3321     Set view = drawingInterface.GetFirstView()
3322     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3324         Set display = view.GetFirstDisplayDimension5()
3325         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3327             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3328             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3330             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3332             If seen.Exists(key) Then
3333                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3336                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3339             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3342         Set view = view.GetNextView()
    Loop
3344     For i = LBound(expected) To UBound(expected)
3345         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3347         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3348         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3350             seen.Remove key
        Else
3352             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3356     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3357     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3368     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3370     Set sheetObject = drawingInterface.GetCurrentSheet()
3371     Require sheetObject, "The new drawing has no current sheet"
3372     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3374     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3375     labels = Array("base", "vertical", "beside")
3376     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3377     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3378     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3379     For k = 0 To 2
3380         Set activeView = views(k)
3381         axes(k) = ViewDrop(activeView)
3382         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3384         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3386     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3387     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3388     ReDim expected(UBound(dims))
3389     For index = 0 To UBound(dims)
3390         dimensionItem = dims(index)
3391         expected(index) = CDbl(dimensionItem(0))
3392         chosenView = -1
3393         For k = 0 To 2
3394             If Not cacheDone(k) Then
3395                 Set activeView = views(k)
3396                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3397                 cacheDone(k) = True
            End If
3399             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3400             If Not plan Is Nothing Then
3401                 chosenView = k
3402                 Exit For
            End If
        Next k
3405         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3406         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3408         outline = activeView.GetOutline()
3409         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3410         text = ""
    stepLabel = currentIdentity & ": Count"
3412         For k = 0 To plan.Count - 1
3413             If k > 0 Then text = text & " + "
3414             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3417         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3419     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3426     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3428     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3429     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3431     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3432     If Err.Number = 0 Then SaveFile path
3433     failureNumber = Err.Number
3434     failure = Err.Description
3435     failingStep = stepLabel
3436     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3438     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3439     stepLabel = failingStep
3440     On Error GoTo 0
3441     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3442     stepLabel = currentIdentity & ": DXF file check"
3443     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3445     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3447     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3449     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3454     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3455     Set BreakCornerFeature = NewestFeature()
3456     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3458     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3464     Set FoldedFlatPattern = FindFeature("FlatPattern")
3465     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3467     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3468     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3469     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3481     along = distance: across = distance * Tan(angle)
3482     If wantFlipped Then
3483         wanted = across: other = along
    Else
3485         wanted = along: other = across
    End If
3487     flipBit = wantFlipped
3488     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3490         doc.ClearSelection2 True
3491         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3492         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3494         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3495         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3496         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3498         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3499         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3500         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3501         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3502         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3504         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3506         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3508         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3509         flipBit = Not flipBit
    Next attempt
3511     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3512     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3519     RecordMitigation "fillet3-variable-doc-example", True, True
3520     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3522     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3524         doc.ClearSelection2 True
3525         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3528     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3529     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3540     RecordMitigation "fillet-variable-featuredata", True, True
3541     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3542     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3543     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3545     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3547     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3548     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3550     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3551     Set edgeArray(0) = edge
3552     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3554     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3556     count = filletData.FilletItemsCount
3557     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3559         RecordMitigation "fillet-variable-access-selections", True, True
3560         firstCount = count
3561         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3562         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3564         accessed = filletData.AccessSelections(doc, Nothing)
3565         failureNumber = Err.Number
3566         failure = Err.Description
3567         Err.Clear
3568         On Error GoTo 0
3569         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3573             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3574             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3576         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3578         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3580         count = filletData.FilletItemsCount
3581         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3583             If accessed Then filletData.ReleaseSelectionAccess
3584             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3586         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3589     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3591     Set ends(1) = edge.GetEndVertex()
3592     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3594         Set filletItem = filletData.GetFilletItemAtIndex(index)
3595         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3596         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3598         point = filletItem.GetPoint()
3599         failure = Err.Description
3600         If Err.Number <> 0 Then point = Empty
3601         Err.Clear
3602         On Error GoTo 0
3603         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3604         matched = -1
3605         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3607             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3609         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3610         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3611         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3613         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3616     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3618     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3619     If VariableFilletFeatureData Is Nothing Then
3620         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3622         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3628     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3633     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3634     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3640     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3642     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3643     If Err.Number <> 0 Then
3644         Err.Clear
3645         SelectionDetail = "sel=?"
3646         Exit Function
    End If
3648     For i = 1 To total
3649         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3651         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3660         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3662         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3664     Err.Clear
3665     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3671     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3673     point = vertex.GetPoint()
3674     If Err.Number <> 0 Or Not IsArray(point) Then
3675         Err.Clear
3676         VertexText = "?"
3677         Exit Function
    End If
3679     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3685     ItemKind = "?"
3686     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3688     found = target.GetPoint()
3689     If Err.Number = 0 Then
3690         ItemKind = "V"
3691         Exit Function
    End If
3693     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3695     Set found = target.GetCurve()
3696     If Err.Number = 0 Then ItemKind = "E"
3697     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3703     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3705     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3706     If Err.Number <> 0 Or filletData Is Nothing Then
3707         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3708         Err.Clear
3709         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3712     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3714     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3716     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3718     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3719     Set edgeArray(0) = edge
3720     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3722     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3724     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3726     Set item = filletData.GetFilletItemAtIndex(0)
3727     If item Is Nothing Then
3728         text = text & " item0=none"
    Else
3730         text = text & " item0=" & ItemKind(item)
    End If
3732     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3733     Err.Clear
3734     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
3739     If Len(steps) > 0 Then steps = steps & " "
3740     If Err.Number <> 0 Then
3741         steps = steps & label & "=ERR"
    Else
3743         steps = steps & label & "=ok"
    End If
3745     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
3754     On Error Resume Next
3755     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3757     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
3758     If Err.Number <> 0 Or varFilletData Is Nothing Then
3759         NoteAdd "def=none " & Left$(Err.Description, 40)
3760         Err.Clear
3761         Exit Function
    End If
3763     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
3765     count = varFilletData.FilletEdgeCount
3766     steps = "ne=" & CStr(count)
3767     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
3769     varFilletData.DefaultRadius = startRadius
3770     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
3772     varFilletData.SetRadius vertex0, startRadius
3773     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
3775     varFilletData.SetRadius vertex1, endRadius
3776     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
3778     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
3780     radius1 = varFilletData.GetRadius(vertex1) * 1000#
3781     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
3782     Err.Clear
3783     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3785     Set created = doc.FeatureManager.CreateFeature(varFilletData)
3786     If Err.Number <> 0 Then
3787         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
3788         Err.Clear
3789         Exit Function
    End If
3791     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
3797     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3799     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3801     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3803     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
3804     If Err.Number <> 0 Then
3805         FilletControlPoint = "ERR"
    Else
3807         FilletControlPoint = YesNo(picked)
    End If
3809     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
3819     chosen = probeCandidate
3820     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3821     middle = (startRadius + endRadius) / 2#
3822     options = 1 Or 4 Or 64 Or 128
3823     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3824     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3826     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3828     Set vertices(1) = edge.GetEndVertex()
3829     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3830     beforeName = NewestName()
3831     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
3833     doc.ClearSelection2 True
3834     Pick edge, False, 1
3835     If chosen = "createfeature-varfillet-data" Then
3836         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
3838         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
3839         NoteAdd "before call " & SelectionDetail()
3840         pairZero(0) = 0#: pairZero(1) = 0#
3841         zeroPair = pairZero
3842         oneZero(0) = 0#
3843         zeroOne = oneZero
3844         onePoint(0) = middle
3845         pointRadius = onePoint
3846         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
3849                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
3852                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
3855                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
3857                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
3860     If Not feature Is Nothing Then returnText = "feature"
3861     NoteAdd "ret=" & returnText
3862     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3864         Set newest = NewestFeature()
3865         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3867             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3869                 NoteAdd "newest=" & newest.Name
3870                 Set feature = newest
            End If
        End If
    End If
3874     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3878     If value Then
3879         YesNo = "True"
    Else
3881         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3890     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3892     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3894     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3895     If selected Or after = before + 1 Then
3896         If Not selected Then
3897             RecordMitigation "feature-select2-false-but-selected", True, True
3898             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3900         Exit Sub
    End If
3902     If Len(byNameType) > 0 Then
3903         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3905         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3907         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3908             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3909             Exit Sub
        End If
    End If
3912     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3918     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3919     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3921         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3923         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3925         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3926         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3927         If grew = 1 Then
3928             If i > 0 Then
3929                 RecordMitigation "start-point-select-type", True, True
3930                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3932             SelectStartPoint = CStr(kinds(i))
3933             Exit Function
        End If
    Next i
3936     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3942     If candidate Is Nothing Then
3943         Set made = NewestFeature()
    Else
3945         Set made = candidate
    End If
3947     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3949     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3951     shown = made.Name
3952     For Each piece In Split(LCase$(wanted), "|")
3953         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3955     If shown = beforeName Or Not found Then
3956         stepLabel = currentIdentity & ": " & apiName
3957         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3959     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3964     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3966     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3970     If returned Then Exit Sub
3971     RecordMitigation "variable-helix-call-returned-false", False, True
3972     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3980     Set helixData = helix.GetDefinition()
3981     If helixData Is Nothing Then
3982         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3983         Exit Sub
    End If
3985     pitchCount = "n/a"
3986     If wantVariable Then
3987         pitchCount = "unreadable"
3988         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3990         pitchCount = CStr(helixData.PitchCount)
3991         If Err.Number <> 0 Then pitchCount = "unreadable"
3992         Err.Clear
3993         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3996     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3998     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
4003     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
4004     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
4006         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
4008     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
4010         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
4012     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
4014         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
4016     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
4017     If wantVariable And IsNumeric(pitchCount) Then
4018         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
4020     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
4027     doc.ClearSelection2 True
4028     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
4029     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
4031     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
4032     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
4033     HelixReadBack made, expected, label, False, 0
4034     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
4043     chosen = probeCandidate
4044     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
4045     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
4047     doc.ClearSelection2 True
4048     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4050         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4052         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
4054         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
4056     beforeName = NewestName()
4057     probeNote = ""
4058     NoteAdd chosen & ": Helixdef " & CStr(defined)
4059     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
4060     If Len(returns) > 0 Then returns = returns & " "
4061     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
4062     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
4064         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
4066         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
4068     For i = 1 To (UBound(regions) + 1) \ 3 - 1
4069         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
4070         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
4072     NoteAdd returns
4073     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
4074     editing = "?"
4075     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4077     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
4078     Err.Clear
4079     On Error GoTo 0
4080     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
4082     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
4083     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
4084     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
4085     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
4086     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
4091     If failed Then
4092         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
4094         HelixReturnText = "-"
    ElseIf CBool(returned) Then
4096         HelixReturnText = "T"
    Else
4098         HelixReturnText = "F"
4099         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
4105     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
4107     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
4108     failed = (Err.Number <> 0)
4109     Err.Clear
4110     On Error GoTo 0
4111     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4116     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4118     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4119     failed = (Err.Number <> 0)
4120     Err.Clear
4121     On Error GoTo 0
4122     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4127     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4129     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4130     failed = (Err.Number <> 0)
4131     Err.Clear
4132     On Error GoTo 0
4133     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4138     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4140     returned = doc.ForceRebuild3(True)
4141     failed = (Err.Number <> 0)
4142     Err.Clear
4143     On Error GoTo 0
4144     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4149     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4158     Set reference = curveFeature.GetSpecificFeature2()
4159     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4161     Set firstEdge = reference.GetFirstSegment()
4162     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4164     Set curveObject = firstEdge.GetCurve()
4165     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4167     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4169     values = curveObject.Evaluate2(startParameter, 1)
4170     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4171     first = LBound(values)
4172     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4173     For i = 0 To 2
4174         helixStart(i) = CDbl(values(first + i))
4175         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4177     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4178     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4179     For i = 0 To 2
4180         helixTangent(i) = helixTangent(i) / length
    Next i
4182     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4189     Set reference = curveFeature.GetSpecificFeature2()
4190     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4192     Set edge = reference.GetFirstSegment()
4193     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4194     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4196         count = reference.GetSegmentCount()
4197         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4199             Set edge = reference.GetNextSegment()
4200             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4203     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4210     helixEndKnown = False
4211     On Error GoTo Unavailable
4212     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4214     Set curveObject = lastEdge.GetCurve()
4215     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4217     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4219     values = curveObject.Evaluate2(endParameter, 1)
4220     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4221     first = LBound(values)
4222     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4223     For i = 0 To 2
4224         helixEnd(i) = CDbl(values(first + i))
4225         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4227     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4228     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4229     For i = 0 To 2
4230         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4232     helixEndKnown = True
4233     Exit Sub
Unavailable:
4235     helixEndKnown = False
4236     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4243     Set edge = CurveEdge(curveFeature, wantEnd)
4244     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4246         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4249         Set vertex = edge.GetStartVertex()
    End If
4251     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4253     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4255     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4257     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4259     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4261     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4262     If wantEnd Then
4263         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4265         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4273     If PlaneHas("path-by-name") Then
4274         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4276         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4279     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4280     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4282         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4284         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4285         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4288         Set reference = curveFeature.GetSpecificFeature2()
4289         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4291         count = reference.GetSegmentCount()
4292         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4294         Set edge = reference.GetFirstSegment()
4295         For i = 1 To count
4296             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4298             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4300             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4302             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4304             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4307         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4308         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4310         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4319     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4321         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4323     SelectSweepPath curveFeature
4324     If PlaneHas("circular-profile") Then
4325         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4327         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4330         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4331         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4333         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4335         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4337         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4339         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4341         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4343         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4346         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4348     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4349         DiagEndFaces
4350         NoteProbe
    End If
4352     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4358     baseName = itemName
4359     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4360     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4365     PlaneBase = ""
4366     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4367     PlaneBase = probeCandidate
4368     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4373     PlaneHas = False
4374     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4379     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4384     For i = LBound(values) To UBound(values)
4385         If i > LBound(values) Then text = text & ","
4386         text = text & NoteNumber(CDbl(values(i)))
    Next i
4388     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4394     first = LBound(matrix)
4395     scaleFactor = CDbl(matrix(first + 12))
4396     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4397     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4398     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4399     For i = 0 To 2
4400         For j = 0 To 2
4401             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4404     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4408     diagLengthKnown = False
4409     diagLength = 0#
4410     diagEdges = 0
4411     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4412     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4420     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4421     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4422     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4423     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4424     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4425     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4426     text = text & " pierce=" & diagPierceText
4427     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4434     diagLengthKnown = False
4435     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4437     Set reference = curveFeature.GetSpecificFeature2()
4438     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4440     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4442     Set edge = reference.GetFirstSegment()
4443     For i = 1 To edgeCount
4444         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4446         Set curve = edge.GetCurve()
4447         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4449         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4451         total = total + curve.GetLength3(lowParameter, highParameter)
4452         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4454         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4456     diagLength = total * 1000#
4457     diagEdges = edgeCount
4458     diagLengthKnown = True
4459     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4461     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4468     diagCentreText = ""
4469     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4471     Set centrePoint = circleSegment.GetCenterPoint2()
4472     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4474     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4476     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4478     sz = centrePoint.Z
4479     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4481     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4482     If Err.Number <> 0 Then GoTo Finish
4483     If Not MatrixUsable(matrix) Then GoTo Finish
4484     model = MatrixInversePoint(matrix, sx, sy, sz)
4485     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4486     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4488     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4494     diagFacesText = ""
4495     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4497     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4498     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4499     For i = LBound(bodies) To UBound(bodies)
4500         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4502         faces = body.GetFaces()
4503         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4504         For j = LBound(faces) To UBound(faces)
4505             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4507             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4509                 box = face.GetBox()
4510                 If Err.Number = 0 And IsArray(box) Then
4511                     first = LBound(box)
4512                     count = count + 1
4513                     If count <= 3 Then
4514                         If Len(text) > 0 Then text = text & ";"
4515                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4518                 Err.Clear
            End If
4520             Err.Clear
        Next j
    Next i
4523     diagFacesText = text
4524     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4526     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4531     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4538     doc.SketchManager.Insert3DSketch True
4539     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4540     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4542     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4543     EndEntity
4544     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4546     doc.SketchManager.Insert3DSketch True
4547     Set sketchFeature = NewestFeature()
4548     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4550     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4552     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4554     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4556     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4564     DiagReset
4565     CurveStart curveFeature
4566     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4567     note = ""
4568     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4569     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4571     CurveEnd curveFeature
4572     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4573     DiagCurveLength curveFeature
4574     chosen = PlaneBase()
4575     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4577     doc.ClearSelection2 True
4578     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4579     first = swRefPlaneReferenceConstraint_Perpendicular
4580     second = swRefPlaneReferenceConstraint_Coincident
4581     If chosen = "origin-on-curve" Then
4582         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4583         second = 0
4584         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4586         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4588         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4590         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4592     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4593     NoteProbe
4594     summary = SelectionSummary()
4595     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4597     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4598     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4599     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4604     If helixStartKnown Then
4605         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4607         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4615     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4617     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4618     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4619     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4620     first = LBound(matrix)
4621     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4622     If dotValue > 1# Then dotValue = 1#
4623     If dotValue < 0.000000000001 Then
4624         angle = 1.5707963267949
    Else
4626         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4628     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4630     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4631     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4632     NoteProbe
4633     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4636         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4637         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4638         If dotValue > 1# Then dotValue = 1#
4639         If dotValue < 0.000000000001 Then
4640             farAngle = 1.5707963267949
        Else
4642             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4644         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4646         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4647             RecordMitigation "profile-plane-through-curve-end", True, True
4648             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4649             For i = 0 To 2
4650                 helixStart(i) = helixEnd(i)
4651                 helixTangent(i) = helixEndTangent(i)
            Next i
4653             localValues = farValues
4654             angle = farAngle
4655             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4658     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4659     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4665     doc.ClearSelection2 True
4666     sketchPlane = "on_plane"
4667     Require planeFeature, "Profile plane was not built"
4668     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4670     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4672     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4677     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4678     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4679     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4686     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4688         diagPierceText = "off"
4689         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4690         Exit Sub
    End If
4692     diagPierceText = "on"
4693     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4695     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4697     Set centrePoint = circleSegment.GetCenterPoint2()
4698     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4700     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4702     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4704     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4706     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4708     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4709     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4711     doc.SketchAddConstraints "sgATPIERCE"
4712     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4713     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4715     doc.ClearSelection2 True
4716     Exit Sub
Skipped:
4718     reason = Err.Description
4719     On Error Resume Next
4720     RecordMitigation "pierce-relation-skipped", True, True
4721     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4722     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4724     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4728     Select Case index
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
4841     Select Case index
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
4954     Select Case index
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
4966     Select Case index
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
5079     checkFailures = ""
5080     checkReport = ""
5081     Select Case index
        Case 0
5083             ExpectVolume 6000.0#
5084             ExpectBound 0, -1, -10.0#
5085             ExpectBound 1, -1, -15.0#
5086             ExpectBound 2, -1, 0.0#
5087             ExpectBound 0, 1, 10.0#
5088             ExpectBound 1, 1, 15.0#
5089             ExpectBound 2, 1, 10.0#
        Case 1
5091             ExpectVolume 7200.0#
5092             ExpectBound 0, -1, -10.0#
5093             ExpectBound 1, -1, -15.0#
5094             ExpectBound 2, -1, 0.0#
5095             ExpectBound 0, 1, 10.0#
5096             ExpectBound 1, 1, 15.0#
5097             ExpectBound 2, 1, 12.0#
        Case 2
5099             ExpectVolume 62831.85#
5100             ExpectBound 0, -1, -30.0#
5101             ExpectBound 1, -1, -30.0#
5102             ExpectBound 2, -1, 0.0#
5103             ExpectBound 0, 1, 30.0#
5104             ExpectBound 1, 1, 30.0#
5105             ExpectBound 2, 1, 40.0#
        Case 3
5107             ExpectVolume 47123.89#
5108             ExpectBound 2, -1, 0.0#
5109             ExpectBound 2, 1, 40.0#
        Case 4
5111             ExpectVolume 5803.65#
5112             ExpectBound 0, -1, -10.0#
5113             ExpectBound 1, -1, -15.0#
5114             ExpectBound 2, -1, 0.0#
5115             ExpectBound 0, 1, 10.0#
5116             ExpectBound 1, 1, 15.0#
5117             ExpectBound 2, 1, 10.0#
        Case 5
5119             ExpectVolume 5671.7#
5120             ExpectBound 0, -1, -10.0#
5121             ExpectBound 1, -1, -15.0#
5122             ExpectBound 2, -1, 0.0#
5123             ExpectBound 0, 1, 10.0#
5124             ExpectBound 1, 1, 15.0#
5125             ExpectBound 2, 1, 10.0#
        Case 6
5127             ExpectVolume 5991.42#
5128             ExpectBound 0, -1, -10.0#
5129             ExpectBound 1, -1, -15.0#
5130             ExpectBound 2, -1, 0.0#
5131             ExpectBound 0, 1, 10.0#
5132             ExpectBound 1, 1, 15.0#
5133             ExpectBound 2, 1, 10.0#
        Case 7
5135             ExpectVolume 5980.69#
5136             ExpectBound 0, -1, -10.0#
5137             ExpectBound 1, -1, -15.0#
5138             ExpectBound 2, -1, 0.0#
5139             ExpectBound 0, 1, 10.0#
5140             ExpectBound 1, 1, 15.0#
5141             ExpectBound 2, 1, 10.0#
        Case 8
5143             ExpectVolume 5982.83#
5144             ExpectBound 0, -1, -10.0#
5145             ExpectBound 1, -1, -15.0#
5146             ExpectBound 2, -1, 0.0#
5147             ExpectBound 0, 1, 10.0#
5148             ExpectBound 1, 1, 15.0#
5149             ExpectBound 2, 1, 10.0#
        Case 9
5151             ExpectBound 0, -1, -10.0#
5152             ExpectBound 1, -1, -15.0#
5153             ExpectBound 2, -1, 0.0#
5154             ExpectBound 0, 1, 10.0#
5155             ExpectBound 1, 1, 15.0#
5156             ExpectBound 2, 1, 10.0#
        Case 10
5158             ExpectBound 0, -1, -10.0#
5159             ExpectBound 1, -1, -15.0#
5160             ExpectBound 2, -1, 0.0#
5161             ExpectBound 0, 1, 10.0#
5162             ExpectBound 1, 1, 15.0#
5163             ExpectBound 2, 1, 10.0#
        Case 11
5165             ExpectVolume 5990.0#
5166             ExpectBound 0, -1, -10.0#
5167             ExpectBound 1, -1, -15.0#
5168             ExpectBound 2, -1, 0.0#
5169             ExpectBound 0, 1, 10.0#
5170             ExpectBound 1, 1, 15.0#
5171             ExpectBound 2, 1, 10.0#
        Case 12
5173             ExpectVolume 5977.5#
5174             ExpectBound 0, -1, -10.0#
5175             ExpectBound 1, -1, -15.0#
5176             ExpectBound 2, -1, 0.0#
5177             ExpectBound 0, 1, 10.0#
5178             ExpectBound 1, 1, 15.0#
5179             ExpectBound 2, 1, 10.0#
        Case 13
5181             ExpectVolume 5980.0#
5182             ExpectBound 0, -1, -10.0#
5183             ExpectBound 1, -1, -15.0#
5184             ExpectBound 2, -1, 0.0#
5185             ExpectBound 0, 1, 10.0#
5186             ExpectBound 1, 1, 15.0#
5187             ExpectBound 2, 1, 10.0#
        Case 14
5189             ExpectVolume 5980.0#
5190             ExpectBound 0, -1, -10.0#
5191             ExpectBound 1, -1, -15.0#
5192             ExpectBound 2, -1, 0.0#
5193             ExpectBound 0, 1, 10.0#
5194             ExpectBound 1, 1, 15.0#
5195             ExpectBound 2, 1, 10.0#
        Case 15
5197             ExpectVolume 5976.91#
5198             ExpectBound 0, -1, -10.0#
5199             ExpectBound 1, -1, -15.0#
5200             ExpectBound 2, -1, 0.0#
5201             ExpectBound 0, 1, 10.0#
5202             ExpectBound 1, 1, 15.0#
5203             ExpectBound 2, 1, 10.0#
        Case 16
5205             ExpectVolume 5976.91#
5206             ExpectBound 0, -1, -10.0#
5207             ExpectBound 1, -1, -15.0#
5208             ExpectBound 2, -1, 0.0#
5209             ExpectBound 0, 1, 10.0#
5210             ExpectBound 1, 1, 15.0#
5211             ExpectBound 2, 1, 10.0#
        Case 17
5213             ExpectVolume 2098.5#
5214             ExpectBound 0, -1, -10.0#
5215             ExpectBound 1, -1, -15.0#
5216             ExpectBound 2, -1, 0.0#
5217             ExpectBound 0, 1, 10.0#
5218             ExpectBound 1, 1, 15.0#
5219             ExpectBound 2, 1, 10.0#
        Case 18
5221             ExpectVolume 2672.0#
5222             ExpectBound 0, -1, -10.0#
5223             ExpectBound 1, -1, -15.0#
5224             ExpectBound 2, -1, 0.0#
5225             ExpectBound 0, 1, 10.0#
5226             ExpectBound 1, 1, 15.0#
5227             ExpectBound 2, 1, 10.0#
        Case 19
5229             ExpectVolume 11623.01#
5230             ExpectBound 0, -1, 0.0#
5231             ExpectBound 1, -1, 0.0#
5232             ExpectBound 2, -1, 0.0#
5233             ExpectBound 0, 1, 60.0#
5234             ExpectBound 1, 1, 40.0#
5235             ExpectBound 2, 1, 5.0#
        Case 20
5237             ExpectVolume 11497.35#
5238             ExpectBound 0, -1, 0.0#
5239             ExpectBound 1, -1, 0.0#
5240             ExpectBound 2, -1, 0.0#
5241             ExpectBound 0, 1, 60.0#
5242             ExpectBound 1, 1, 40.0#
5243             ExpectBound 2, 1, 5.0#
        Case 21
5245             ExpectVolume 13288.94#
5246             ExpectBound 0, -1, -30.0#
5247             ExpectBound 1, -1, -30.0#
5248             ExpectBound 2, -1, 0.0#
5249             ExpectBound 0, 1, 30.0#
5250             ExpectBound 1, 1, 30.0#
5251             ExpectBound 2, 1, 5.0#
        Case 22
5253             ExpectVolume 13006.19#
5254             ExpectBound 0, -1, -30.0#
5255             ExpectBound 1, -1, -30.0#
5256             ExpectBound 2, -1, 0.0#
5257             ExpectBound 0, 1, 30.0#
5258             ExpectBound 1, 1, 30.0#
5259             ExpectBound 2, 1, 5.0#
        Case 23
5261             ExpectVolume 6250.0#
5262             ExpectBound 0, -1, -10.0#
5263             ExpectBound 1, -1, -20.0#
5264             ExpectBound 2, -1, 0.0#
5265             ExpectBound 0, 1, 10.0#
5266             ExpectBound 1, 1, 20.0#
5267             ExpectBound 2, 1, 10.0#
        Case 24
5269             ExpectVolume 6300.0#
5270             ExpectBound 0, -1, -10.0#
5271             ExpectBound 1, -1, -20.0#
5272             ExpectBound 2, -1, 0.0#
5273             ExpectBound 0, 1, 10.0#
5274             ExpectBound 1, 1, 20.0#
5275             ExpectBound 2, 1, 10.0#
        Case 25
5277             ExpectVolume 825.71#
        Case 26
5279             ExpectVolume 1290.17#
        Case 27
5281             ExpectBound 0, -1, -10.0#
5282             ExpectBound 1, -1, -10.0#
5283             ExpectBound 2, -1, 0.0#
5284             ExpectBound 0, 1, 10.0#
5285             ExpectBound 1, 1, 10.0#
5286             ExpectBound 2, 1, 30.0#
        Case 28
5288             ExpectBound 0, -1, -10.0#
5289             ExpectBound 1, -1, -10.0#
5290             ExpectBound 2, -1, 0.0#
5291             ExpectBound 0, 1, 10.0#
5292             ExpectBound 1, 1, 10.0#
5293             ExpectBound 2, 1, 40.0#
        Case 29
5295             ExpectVolume 6000.0#
5296             ExpectSize 0, 20.0#
5297             ExpectSize 1, 30.0#
5298             ExpectSize 2, 10.0#
        Case 30
5300             ExpectVolume 9375.0#
5301             ExpectSize 0, 25.0#
5302             ExpectSize 1, 30.0#
5303             ExpectSize 2, 12.5#
        Case 31
5305             ExpectVolume 392.7#
5306             ExpectBound 0, -1, -5.0#
5307             ExpectBound 1, -1, -5.0#
5308             ExpectBound 2, -1, 15.0#
5309             ExpectBound 0, 1, 5.0#
5310             ExpectBound 1, 1, 5.0#
5311             ExpectBound 2, 1, 20.0#
        Case 32
5313             ExpectVolume 392.7#
5314             ExpectBound 0, -1, -5.0#
5315             ExpectBound 1, -1, -5.0#
5316             ExpectBound 2, -1, 20.0#
5317             ExpectBound 0, 1, 5.0#
5318             ExpectBound 1, 1, 5.0#
5319             ExpectBound 2, 1, 25.0#
        Case 33
5321             ExpectVolume 299.43#
        Case 34
5323             ExpectVolume 318.09#
        Case 35
5325             ExpectVolume 6000.0#
5326             ExpectBound 0, -1, -10.0#
5327             ExpectBound 1, -1, -15.0#
5328             ExpectBound 2, -1, 0.0#
5329             ExpectBound 0, 1, 10.0#
5330             ExpectBound 1, 1, 15.0#
5331             ExpectBound 2, 1, 10.0#
        Case 36
5333             ExpectVolume 6000.0#
5334             ExpectBound 0, -1, -10.0#
5335             ExpectBound 1, -1, -15.0#
5336             ExpectBound 2, -1, 0.0#
5337             ExpectBound 0, 1, 10.0#
5338             ExpectBound 1, 1, 15.0#
5339             ExpectBound 2, 1, 10.0#
        Case 37
5341             ExpectVolume 392.7#
5342             ExpectSize 0, 5.0#
5343             ExpectSize 1, 5.0#
5344             ExpectSize 2, 20.0#
        Case 38
5346             ExpectVolume 12000.0#
5347             ExpectBound 0, -1, 0.0#
5348             ExpectBound 1, -1, 0.0#
5349             ExpectBound 2, -1, 0.0#
5350             ExpectBound 0, 1, 100.0#
5351             ExpectBound 1, 1, 60.0#
5352             ExpectBound 2, 1, 2.0#
5353             ExpectSheet "bend_radius", 1.0#
5354             ExpectSheet "k_factor", 0.44#
5355             ExpectSheet "thickness", 2.0#
        Case 39
5357             ExpectVolume 15000.0#
5358             ExpectBound 0, -1, 0.0#
5359             ExpectBound 1, -1, 0.0#
5360             ExpectBound 2, -1, 0.0#
5361             ExpectBound 0, 1, 100.0#
5362             ExpectBound 1, 1, 60.0#
5363             ExpectBound 2, 1, 2.5#
5364             ExpectSheet "bend_radius", 1.0#
5365             ExpectSheet "k_factor", 0.44#
5366             ExpectSheet "thickness", 2.5#
        Case 40
5368             ExpectVolume 15428.32#
5369             ExpectBound 0, -1, 0.0#
5370             ExpectBound 1, -1, 0.0#
5371             ExpectBound 2, -1, 0.0#
5372             ExpectBound 0, 1, 100.0#
5373             ExpectBound 2, 1, 20.0#
5374             ExpectSheet "bend_radius", 1.0#
5375             ExpectSheet "k_factor", 0.44#
5376             ExpectSheet "thickness", 2.0#
        Case 41
5378             ExpectVolume 16428.32#
5379             ExpectBound 0, -1, 0.0#
5380             ExpectBound 1, -1, 0.0#
5381             ExpectBound 2, -1, 0.0#
5382             ExpectBound 0, 1, 100.0#
5383             ExpectBound 2, 1, 25.0#
5384             ExpectSheet "bend_radius", 1.0#
5385             ExpectSheet "k_factor", 0.44#
5386             ExpectSheet "thickness", 2.0#
        Case 42
5388             ExpectSheet "bend_radius", 1.0#
5389             ExpectSheet "k_factor", 0.44#
5390             ExpectSheet "thickness", 2.0#
        Case 43
5392             ExpectSheet "bend_radius", 1.0#
5393             ExpectSheet "k_factor", 0.44#
5394             ExpectSheet "thickness", 2.0#
        Case 44
5396             ExpectSheet "bend_radius", 1.0#
5397             ExpectSheet "k_factor", 0.44#
5398             ExpectSheet "thickness", 2.0#
        Case 45
5400             ExpectBound 0, -1, 0.0#
5401             ExpectBound 1, -1, 0.0#
5402             ExpectBound 2, -1, 0.0#
5403             ExpectBound 0, 1, 100.0#
5404             ExpectBound 2, 1, 20.0#
5405             ExpectSheet "bend_radius", 1.0#
5406             ExpectSheet "k_factor", 0.44#
5407             ExpectSheet "thickness", 2.0#
        Case 46
5409             ExpectBound 0, -1, 0.0#
5410             ExpectBound 1, -1, 0.0#
5411             ExpectBound 2, -1, 0.0#
5412             ExpectBound 0, 1, 100.0#
5413             ExpectBound 2, 1, 20.0#
5414             ExpectSheet "bend_radius", 1.0#
5415             ExpectSheet "k_factor", 0.44#
5416             ExpectSheet "thickness", 2.0#
        Case 47
5418             ExpectVolume 15428.32#
5419             ExpectBound 0, -1, 0.0#
5420             ExpectBound 1, -1, 0.0#
5421             ExpectBound 2, -1, 0.0#
5422             ExpectBound 0, 1, 100.0#
5423             ExpectBound 2, 1, 20.0#
5424             ExpectSheet "bend_radius", 1.0#
5425             ExpectSheet "k_factor", 0.44#
5426             ExpectSheet "thickness", 2.0#
        Case 49
5428             ExpectVolume 15342.48#
5429             ExpectBound 0, -1, 0.0#
5430             ExpectBound 1, -1, 0.0#
5431             ExpectBound 2, -1, 0.0#
5432             ExpectBound 0, 1, 100.0#
5433             ExpectBound 2, 1, 20.0#
5434             ExpectSheet "bend_radius", 2.0#
5435             ExpectSheet "k_factor", 0.3#
5436             ExpectSheet "thickness", 2.0#
        Case 50
5438             ExpectBound 0, -1, 0.0#
5439             ExpectBound 1, -1, 0.0#
5440             ExpectBound 2, -1, 0.0#
5441             ExpectBound 2, 1, 20.0#
5442             ExpectSheet "bend_radius", 1.0#
5443             ExpectSheet "k_factor", 0.44#
5444             ExpectSheet "thickness", 2.0#
        Case 51
5446             ExpectBound 0, -1, 0.0#
5447             ExpectBound 1, -1, 0.0#
5448             ExpectBound 2, -1, 0.0#
5449             ExpectBound 2, 1, 20.0#
5450             ExpectSheet "bend_radius", 1.0#
5451             ExpectSheet "k_factor", 0.44#
5452             ExpectSheet "thickness", 2.0#
        Case 52
5454             ExpectBound 0, -1, 0.0#
5455             ExpectBound 1, -1, 0.0#
5456             ExpectBound 2, -1, 0.0#
5457             ExpectBound 2, 1, 20.0#
5458             ExpectSheet "bend_radius", 1.0#
5459             ExpectSheet "k_factor", 0.44#
5460             ExpectSheet "thickness", 2.0#
        Case 53
5462             ExpectBound 0, -1, 0.0#
5463             ExpectBound 1, -1, 0.0#
5464             ExpectBound 2, -1, 0.0#
5465             ExpectBound 2, 1, 20.0#
5466             ExpectSheet "bend_radius", 1.0#
5467             ExpectSheet "k_factor", 0.44#
5468             ExpectSheet "thickness", 2.0#
        Case 54
5470             ExpectBound 0, -1, 0.0#
5471             ExpectBound 1, -1, 0.0#
5472             ExpectBound 2, -1, 0.0#
5473             ExpectBound 2, 1, 20.0#
5474             ExpectSheet "bend_radius", 1.0#
5475             ExpectSheet "k_factor", 0.44#
5476             ExpectSheet "thickness", 2.0#
        Case 55
5478             ExpectBound 0, -1, 0.0#
5479             ExpectBound 1, -1, 0.0#
5480             ExpectBound 2, -1, 0.0#
5481             ExpectBound 2, 1, 20.0#
5482             ExpectSheet "bend_radius", 1.0#
5483             ExpectSheet "k_factor", 0.44#
5484             ExpectSheet "thickness", 2.0#
        Case 56
5486             ExpectVolume 16970.8#
5487             ExpectSheet "bend_radius", 1.0#
5488             ExpectSheet "k_factor", 0.44#
5489             ExpectSheet "thickness", 2.0#
        Case 57
5491             ExpectVolume 17027.88#
5492             ExpectSheet "bend_radius", 1.0#
5493             ExpectSheet "k_factor", 0.44#
5494             ExpectSheet "thickness", 2.0#
        Case 61
5496             ExpectVolume 16970.8#
5497             ExpectSheet "bend_radius", 1.0#
5498             ExpectSheet "k_factor", 0.44#
5499             ExpectSheet "thickness", 2.0#
        Case 62
5501             ExpectSheet "bend_radius", 1.0#
5502             ExpectSheet "k_factor", 0.44#
5503             ExpectSheet "thickness", 2.0#
        Case 63
5505             ExpectBound 0, -1, 0.0#
5506             ExpectBound 1, -1, 0.0#
5507             ExpectBound 2, -1, 0.0#
5508             ExpectBound 2, 1, 20.0#
5509             ExpectSheet "bend_radius", 1.0#
5510             ExpectSheet "k_factor", 0.44#
5511             ExpectSheet "thickness", 2.0#
        Case 64
5513             ExpectVolume 15428.32#
5514             ExpectSheet "bend_radius", 1.0#
5515             ExpectSheet "k_factor", 0.44#
5516             ExpectSheet "thickness", 2.0#
        Case 65
5518             ExpectVolume 15428.32#
5519             ExpectSheet "bend_radius", 1.0#
5520             ExpectSheet "k_factor", 0.44#
5521             ExpectSheet "thickness", 2.0#
        Case 66
5523             ExpectVolume 15428.32#
5524             ExpectSheet "bend_radius", 1.0#
5525             ExpectSheet "k_factor", 0.44#
5526             ExpectSheet "thickness", 2.0#
        Case 67
5528             ExpectVolume 15428.32#
5529             ExpectSheet "bend_radius", 1.0#
5530             ExpectSheet "k_factor", 0.44#
5531             ExpectSheet "thickness", 2.0#
        Case 68
5533             ExpectVolume 11996.14#
5534             ExpectBound 0, -1, 0.0#
5535             ExpectBound 1, -1, 0.0#
5536             ExpectBound 2, -1, 0.0#
5537             ExpectBound 0, 1, 100.0#
5538             ExpectBound 1, 1, 60.0#
5539             ExpectBound 2, 1, 2.0#
5540             ExpectSheet "bend_radius", 1.0#
5541             ExpectSheet "k_factor", 0.44#
5542             ExpectSheet "thickness", 2.0#
        Case 69
5544             ExpectVolume 11989.27#
5545             ExpectBound 0, -1, 0.0#
5546             ExpectBound 1, -1, 0.0#
5547             ExpectBound 2, -1, 0.0#
5548             ExpectBound 0, 1, 100.0#
5549             ExpectBound 1, 1, 60.0#
5550             ExpectBound 2, 1, 2.0#
5551             ExpectSheet "bend_radius", 1.0#
5552             ExpectSheet "k_factor", 0.44#
5553             ExpectSheet "thickness", 2.0#
        Case 70
5555             ExpectVolume 11984.55#
5556             ExpectBound 0, -1, 0.0#
5557             ExpectBound 1, -1, 0.0#
5558             ExpectBound 2, -1, 0.0#
5559             ExpectBound 0, 1, 100.0#
5560             ExpectBound 1, 1, 60.0#
5561             ExpectBound 2, 1, 2.0#
5562             ExpectSheet "bend_radius", 1.0#
5563             ExpectSheet "k_factor", 0.44#
5564             ExpectSheet "thickness", 2.0#
        Case 71
5566             ExpectVolume 11943.45#
5567             ExpectBound 0, -1, 0.0#
5568             ExpectBound 1, -1, 0.0#
5569             ExpectBound 2, -1, 0.0#
5570             ExpectBound 0, 1, 100.0#
5571             ExpectBound 1, 1, 60.0#
5572             ExpectBound 2, 1, 2.0#
5573             ExpectSheet "bend_radius", 1.0#
5574             ExpectSheet "k_factor", 0.44#
5575             ExpectSheet "thickness", 2.0#
        Case 72
5577             ExpectVolume 11830.35#
5578             ExpectBound 0, -1, 0.0#
5579             ExpectBound 1, -1, 0.0#
5580             ExpectBound 2, -1, 0.0#
5581             ExpectBound 0, 1, 100.0#
5582             ExpectBound 1, 1, 60.0#
5583             ExpectBound 2, 1, 2.0#
5584             ExpectSheet "bend_radius", 1.0#
5585             ExpectSheet "k_factor", 0.44#
5586             ExpectSheet "thickness", 2.0#
        Case 73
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
        Case 74
5599             ExpectVolume 11660.71#
5600             ExpectBound 0, -1, 0.0#
5601             ExpectBound 1, -1, 0.0#
5602             ExpectBound 2, -1, 0.0#
5603             ExpectBound 0, 1, 100.0#
5604             ExpectBound 1, 1, 60.0#
5605             ExpectBound 2, 1, 2.0#
5606             ExpectSheet "bend_radius", 1.0#
5607             ExpectSheet "k_factor", 0.44#
5608             ExpectSheet "thickness", 2.0#
        Case 98
5610             ExpectVolume 791.888#
5611             ExpectBound 0, -1, -11.0#
5612             ExpectBound 1, -1, -0.997#
5613             ExpectBound 2, -1, -11.0#
5614             ExpectBound 0, 1, 11.0#
5615             ExpectBound 1, 1, 20.997#
5616             ExpectBound 2, 1, 11.0#
        Case 99
5618             ExpectVolume 791.888#
5619             ExpectBound 0, -1, -11.0#
5620             ExpectBound 1, -1, -20.997#
5621             ExpectBound 2, -1, -11.0#
5622             ExpectBound 0, 1, 11.0#
5623             ExpectBound 1, 1, 0.997#
5624             ExpectBound 2, 1, 11.0#
        Case 100
5626             ExpectVolume 791.888#
5627             ExpectBound 0, -1, -11.0#
5628             ExpectBound 1, -1, -0.997#
5629             ExpectBound 2, -1, -11.0#
5630             ExpectBound 0, 1, 11.0#
5631             ExpectBound 1, 1, 20.997#
5632             ExpectBound 2, 1, 11.0#
        Case 101
5634             ExpectVolume 791.888#
5635             ExpectBound 0, -1, -11.0#
5636             ExpectBound 1, -1, -0.997#
5637             ExpectBound 2, -1, -11.0#
5638             ExpectBound 0, 1, 11.0#
5639             ExpectBound 1, 1, 20.997#
5640             ExpectBound 2, 1, 11.0#
        Case 102
5642             ExpectVolume 791.888#
5643             ExpectBound 0, -1, -11.0#
5644             ExpectBound 1, -1, -0.997#
5645             ExpectBound 2, -1, -11.0#
5646             ExpectBound 0, 1, 11.0#
5647             ExpectBound 1, 1, 20.997#
5648             ExpectBound 2, 1, 11.0#
        Case 103
5650             ExpectVolume 1580.51#
5651             ExpectBound 1, -1, -1.0#
5652             ExpectBound 1, 1, 1.0#
5653             ExpectSize 0, 57.023#
5654             ExpectSize 1, 2.0#
5655             ExpectSize 2, 59.512#
        Case 104
5657             ExpectBound 1, -1, -0.997#
5658             ExpectBound 1, 1, 20.998#
5659             ExpectSize 0, 28.173#
5660             ExpectSize 1, 21.995#
5661             ExpectSize 2, 28.612#
        Case 105
5663             ExpectBound 0, -1, -11.0#
5664             ExpectBound 1, -1, -0.997#
5665             ExpectBound 2, -1, -11.0#
5666             ExpectBound 0, 1, 11.0#
5667             ExpectBound 2, 1, 11.0#
        Case 106
5669             ExpectVolume 9608.63#
5670             ExpectBound 0, -1, 0.0#
5671             ExpectBound 1, -1, 0.0#
5672             ExpectBound 2, -1, 0.0#
5673             ExpectBound 0, 1, 40.0#
5674             ExpectBound 1, 1, 30.0#
5675             ExpectBound 2, 1, 30.0#
    End Select
5677     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5681     Select Case index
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
5708     Select Case index
        Case 9
5710             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5711             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5712             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5713             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
5715             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5716             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5717             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5718             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 50
5720             If number = 1 Then CandidateName = "length-less-thickness"
5721             If number = 2 Then CandidateName = "profile-less-thickness"
5722             If number = 3 Then CandidateName = "offset-less-thickness"
5723             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5725             If number = 1 Then CandidateName = "length-less-thickness"
5726             If number = 2 Then CandidateName = "profile-less-thickness"
5727             If number = 3 Then CandidateName = "offset-less-thickness"
5728             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5730             If number = 1 Then CandidateName = "length-less-thickness"
5731             If number = 2 Then CandidateName = "profile-less-thickness"
5732             If number = 3 Then CandidateName = "offset-less-thickness"
5733             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5735             If number = 1 Then CandidateName = "length-less-thickness"
5736             If number = 2 Then CandidateName = "profile-less-thickness"
5737             If number = 3 Then CandidateName = "offset-less-thickness"
5738             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5740             If number = 1 Then CandidateName = "length-less-thickness"
5741             If number = 2 Then CandidateName = "profile-less-thickness"
5742             If number = 3 Then CandidateName = "offset-less-thickness"
5743             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5745             If number = 1 Then CandidateName = "length-less-thickness"
5746             If number = 2 Then CandidateName = "profile-less-thickness"
5747             If number = 3 Then CandidateName = "offset-less-thickness"
5748             If number = 4 Then CandidateName = "unchanged-length"
        Case 56
5750             If number = 1 Then CandidateName = "reverse-false"
5751             If number = 2 Then CandidateName = "reverse-true"
5752             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5753             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 57
5755             If number = 1 Then CandidateName = "reverse-false"
5756             If number = 2 Then CandidateName = "reverse-true"
5757             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5758             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5760             If number = 1 Then CandidateName = "reverse-false"
5761             If number = 2 Then CandidateName = "reverse-true"
5762             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5763             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5765             If number = 1 Then CandidateName = "reverse-false"
5766             If number = 2 Then CandidateName = "reverse-true"
5767             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5768             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 63
5770             If number = 1 Then CandidateName = "length-less-thickness"
5771             If number = 2 Then CandidateName = "profile-less-thickness"
5772             If number = 3 Then CandidateName = "offset-less-thickness"
5773             If number = 4 Then CandidateName = "unchanged-length"
        Case 87
5775             If number = 1 Then CandidateName = "edge-distance-align1"
5776             If number = 2 Then CandidateName = "edge-distance-align2"
5777             If number = 3 Then CandidateName = "face-distance-align1"
5778             If number = 4 Then CandidateName = "face-distance-align2"
5779             If number = 5 Then CandidateName = "face-distance-flip"
        Case 98
5781             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5782             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5783             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5784             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5785             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5786             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5787             If number = 7 Then CandidateName = "edge-start-vertex"
5788             If number = 8 Then CandidateName = "curve-start-vertex"
5789             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5791             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5792             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5793             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5794             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5795             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5796             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5797             If number = 7 Then CandidateName = "edge-start-vertex"
5798             If number = 8 Then CandidateName = "curve-start-vertex"
5799             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5801             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5802             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5803             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5804             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5805             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5806             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5807             If number = 7 Then CandidateName = "edge-start-vertex"
5808             If number = 8 Then CandidateName = "curve-start-vertex"
5809             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5811             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5812             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5813             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5814             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5815             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5816             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5817             If number = 7 Then CandidateName = "edge-start-vertex"
5818             If number = 8 Then CandidateName = "curve-start-vertex"
5819             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5821             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5822             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5823             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5824             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5825             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5826             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5827             If number = 7 Then CandidateName = "edge-start-vertex"
5828             If number = 8 Then CandidateName = "curve-start-vertex"
5829             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5831             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5832             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5833             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5834             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5835             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5836             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5837             If number = 7 Then CandidateName = "edge-start-vertex"
5838             If number = 8 Then CandidateName = "curve-start-vertex"
5839             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5841             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5842             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5843             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5844             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5845             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5846             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5847             If number = 7 Then CandidateName = "edge-start-vertex"
5848             If number = 8 Then CandidateName = "curve-start-vertex"
5849             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 105
5851             If number = 1 Then CandidateName = "segments-only-height-pitch"
5852             If number = 2 Then CandidateName = "first-pitch-before-insert"
5853             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5858     Select Case index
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
5971     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5975     Select Case index
        Case 107: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5981     Select Case index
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
6058             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6059             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
6061             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6062             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
6064             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6065             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
6067             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6068             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
6070             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6071             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
6073             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6074             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
6076             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6077             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6079             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6080             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6082             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6083             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6085             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6086             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6088             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6089             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 86
6091             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6092             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6094             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6095             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6097             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6098             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6100             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6101             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 90
6103             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6104             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6106             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6107             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6109             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6110             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6112             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6113             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6115             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6116             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6118             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6119             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6121             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6122             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
6124             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6125             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
6136             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6141     Select Case index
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
6174     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6177     doc.ClearSelection2 True
6178     StartSketch "XY", Nothing, 0.0#
6179     p = LocalPoint(0.0#, 0.0#, 0.0#)
6180     q = p
6181     p(0) = p(0) - 0.01#
6182     p(1) = p(1) - 0.015#
6183     q(0) = q(0) + 0.01#
6184     q(1) = q(1) + 0.015#
6185     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6186     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6188     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6189     EndEntity
6190     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6191     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6192     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6194     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6196     doc.SketchManager.InsertSketch True
6197     Set feature = NewestFeature()
6198     Remember "0", feature
6199     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6202     doc.ClearSelection2 True
6203     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6205     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6207     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6208     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6216     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6219     doc.ClearSelection2 True
6220     StartSketch "XY", Nothing, 0.0#
6221     p = LocalPoint(0.0#, 0.0#, 0.0#)
6222     q = p
6223     p(0) = p(0) - 0.01#
6224     p(1) = p(1) - 0.015#
6225     q(0) = q(0) + 0.01#
6226     q(1) = q(1) + 0.015#
6227     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6228     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6230     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6231     EndEntity
6232     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6233     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6234     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6236     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6238     doc.SketchManager.InsertSketch True
6239     Set feature = NewestFeature()
6240     Remember "0", feature
6241     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6244     doc.ClearSelection2 True
6245     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6247     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6249     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6250     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6259     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6262     doc.ClearSelection2 True
6263     StartSketch "XZ", Nothing, 0.0#
6264     p = LocalPoint(0.02#, 0.0#, 0.0#)
6265     q = LocalPoint(0.03#, 0.0#, 0.04#)
6266     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6267     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6269     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6270     EndEntity
6271     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6272     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6273     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6275     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6277     doc.SketchManager.InsertSketch True
6278     Set feature = NewestFeature()
6279     Remember "0", feature
6280     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6283     doc.ClearSelection2 True
6284     Set feature = Ref("last")
6285     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6289     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6291     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6293     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6294     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6303     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6306     doc.ClearSelection2 True
6307     StartSketch "XZ", Nothing, 0.0#
6308     p = LocalPoint(0.02#, 0.0#, 0.0#)
6309     q = LocalPoint(0.03#, 0.0#, 0.04#)
6310     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6311     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6313     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6314     EndEntity
6315     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6316     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6317     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6321     doc.SketchManager.InsertSketch True
6322     Set feature = NewestFeature()
6323     Remember "0", feature
6324     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6327     doc.ClearSelection2 True
6328     Set feature = Ref("last")
6329     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6331     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6333     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6335     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6337     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6338     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6347     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6350     doc.ClearSelection2 True
6351     StartSketch "XY", Nothing, 0.0#
6352     p = LocalPoint(0.0#, 0.0#, 0.0#)
6353     q = p
6354     p(0) = p(0) - 0.01#
6355     p(1) = p(1) - 0.015#
6356     q(0) = q(0) + 0.01#
6357     q(1) = q(1) + 0.015#
6358     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6359     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6361     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6362     EndEntity
6363     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6364     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6365     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6367     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6369     doc.SketchManager.InsertSketch True
6370     Set feature = NewestFeature()
6371     Remember "0", feature
6372     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6375     doc.ClearSelection2 True
6376     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6378     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6380     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6381     Remember "1", feature
6382     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6385     doc.ClearSelection2 True
6386     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6387     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6389     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6390     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6399     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6402     doc.ClearSelection2 True
6403     StartSketch "XY", Nothing, 0.0#
6404     p = LocalPoint(0.0#, 0.0#, 0.0#)
6405     q = p
6406     p(0) = p(0) - 0.01#
6407     p(1) = p(1) - 0.015#
6408     q(0) = q(0) + 0.01#
6409     q(1) = q(1) + 0.015#
6410     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6411     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6413     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6414     EndEntity
6415     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6416     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6417     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6419     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6421     doc.SketchManager.InsertSketch True
6422     Set feature = NewestFeature()
6423     Remember "0", feature
6424     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6427     doc.ClearSelection2 True
6428     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6430     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6432     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6433     Remember "1", feature
6434     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6437     doc.ClearSelection2 True
6438     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6439     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6441     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6442     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6450     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6453     doc.ClearSelection2 True
6454     StartSketch "XY", Nothing, 0.0#
6455     p = LocalPoint(0.0#, 0.0#, 0.0#)
6456     q = p
6457     p(0) = p(0) - 0.01#
6458     p(1) = p(1) - 0.015#
6459     q(0) = q(0) + 0.01#
6460     q(1) = q(1) + 0.015#
6461     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6462     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6464     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6465     EndEntity
6466     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6467     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6468     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6470     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6472     doc.SketchManager.InsertSketch True
6473     Set feature = NewestFeature()
6474     Remember "0", feature
6475     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6478     doc.ClearSelection2 True
6479     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6481     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6483     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6484     Remember "1", feature
6485     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6488     doc.ClearSelection2 True
6489     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6491     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6492     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6493     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6501     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6504     doc.ClearSelection2 True
6505     StartSketch "XY", Nothing, 0.0#
6506     p = LocalPoint(0.0#, 0.0#, 0.0#)
6507     q = p
6508     p(0) = p(0) - 0.01#
6509     p(1) = p(1) - 0.015#
6510     q(0) = q(0) + 0.01#
6511     q(1) = q(1) + 0.015#
6512     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6513     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6515     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6516     EndEntity
6517     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6518     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6519     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6523     doc.SketchManager.InsertSketch True
6524     Set feature = NewestFeature()
6525     Remember "0", feature
6526     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6529     doc.ClearSelection2 True
6530     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6532     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6534     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6535     Remember "1", feature
6536     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6539     doc.ClearSelection2 True
6540     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6542     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6543     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6544     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6552     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6555     doc.ClearSelection2 True
6556     StartSketch "XY", Nothing, 0.0#
6557     p = LocalPoint(0.0#, 0.0#, 0.0#)
6558     q = p
6559     p(0) = p(0) - 0.01#
6560     p(1) = p(1) - 0.015#
6561     q(0) = q(0) + 0.01#
6562     q(1) = q(1) + 0.015#
6563     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6564     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6566     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6567     EndEntity
6568     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6569     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6570     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6572     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6574     doc.SketchManager.InsertSketch True
6575     Set feature = NewestFeature()
6576     Remember "0", feature
6577     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6580     doc.ClearSelection2 True
6581     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6583     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6585     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6586     Remember "1", feature
6587     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6590     doc.ClearSelection2 True
6591     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6592     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6594     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6595     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6596     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6606     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6607     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6609     doc.ClearSelection2 True
6610     StartSketch "XY", Nothing, 0.0#
6611     p = LocalPoint(0.0#, 0.0#, 0.0#)
6612     q = p
6613     p(0) = p(0) - 0.01#
6614     p(1) = p(1) - 0.015#
6615     q(0) = q(0) + 0.01#
6616     q(1) = q(1) + 0.015#
6617     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6618     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6620     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6621     EndEntity
6622     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6623     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6624     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6626     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6628     doc.SketchManager.InsertSketch True
6629     Set feature = NewestFeature()
6630     Remember "0", feature
6631     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
6635     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6637     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6639     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6640     Remember "1", feature
6641     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6644     doc.ClearSelection2 True
6645     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6646     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6647     If Not IsFilletCandidate(probeCandidate) Then
6648         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6649         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6651         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6652         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6653         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6655         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6657     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6658     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6668     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6671     doc.ClearSelection2 True
6672     StartSketch "XY", Nothing, 0.0#
6673     p = LocalPoint(0.0#, 0.0#, 0.0#)
6674     q = p
6675     p(0) = p(0) - 0.01#
6676     p(1) = p(1) - 0.015#
6677     q(0) = q(0) + 0.01#
6678     q(1) = q(1) + 0.015#
6679     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6680     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6682     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6683     EndEntity
6684     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6685     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6686     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6688     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6690     doc.SketchManager.InsertSketch True
6691     Set feature = NewestFeature()
6692     Remember "0", feature
6693     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6696     doc.ClearSelection2 True
6697     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6699     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6701     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6702     Remember "1", feature
6703     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6706     doc.ClearSelection2 True
6707     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6708     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6709     If Not IsFilletCandidate(probeCandidate) Then
6710         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6711         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6713         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6714         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6715         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6717         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6719     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6720     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6728     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6731     doc.ClearSelection2 True
6732     StartSketch "XY", Nothing, 0.0#
6733     p = LocalPoint(0.0#, 0.0#, 0.0#)
6734     q = p
6735     p(0) = p(0) - 0.01#
6736     p(1) = p(1) - 0.015#
6737     q(0) = q(0) + 0.01#
6738     q(1) = q(1) + 0.015#
6739     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6740     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6742     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6743     EndEntity
6744     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6745     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6746     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6748     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6750     doc.SketchManager.InsertSketch True
6751     Set feature = NewestFeature()
6752     Remember "0", feature
6753     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6756     doc.ClearSelection2 True
6757     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6759     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6761     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6762     Remember "1", feature
6763     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6766     doc.ClearSelection2 True
6767     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6769     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6770     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6771     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6782     doc.ClearSelection2 True
6783     StartSketch "XY", Nothing, 0.0#
6784     p = LocalPoint(0.0#, 0.0#, 0.0#)
6785     q = p
6786     p(0) = p(0) - 0.01#
6787     p(1) = p(1) - 0.015#
6788     q(0) = q(0) + 0.01#
6789     q(1) = q(1) + 0.015#
6790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6791     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6793     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6794     EndEntity
6795     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6796     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6797     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6799     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6801     doc.SketchManager.InsertSketch True
6802     Set feature = NewestFeature()
6803     Remember "0", feature
6804     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6807     doc.ClearSelection2 True
6808     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6810     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6812     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6813     Remember "1", feature
6814     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6817     doc.ClearSelection2 True
6818     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6820     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6821     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6822     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6830     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6833     doc.ClearSelection2 True
6834     StartSketch "XY", Nothing, 0.0#
6835     p = LocalPoint(0.0#, 0.0#, 0.0#)
6836     q = p
6837     p(0) = p(0) - 0.01#
6838     p(1) = p(1) - 0.015#
6839     q(0) = q(0) + 0.01#
6840     q(1) = q(1) + 0.015#
6841     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6842     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6844     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6845     EndEntity
6846     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6847     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6848     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6850     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6852     doc.SketchManager.InsertSketch True
6853     Set feature = NewestFeature()
6854     Remember "0", feature
6855     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6858     doc.ClearSelection2 True
6859     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6861     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6863     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6864     Remember "1", feature
6865     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6868     doc.ClearSelection2 True
6869     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6870     If swMajor >= 34 Then
6871         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6873         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6876         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6878     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6879     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6887     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6890     doc.ClearSelection2 True
6891     StartSketch "XY", Nothing, 0.0#
6892     p = LocalPoint(0.0#, 0.0#, 0.0#)
6893     q = p
6894     p(0) = p(0) - 0.01#
6895     p(1) = p(1) - 0.015#
6896     q(0) = q(0) + 0.01#
6897     q(1) = q(1) + 0.015#
6898     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6899     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6901     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6902     EndEntity
6903     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6904     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6905     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6907     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6909     doc.SketchManager.InsertSketch True
6910     Set feature = NewestFeature()
6911     Remember "0", feature
6912     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6915     doc.ClearSelection2 True
6916     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6918     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6920     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6921     Remember "1", feature
6922     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6925     doc.ClearSelection2 True
6926     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6927     If swMajor >= 34 Then
6928         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6930         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6933         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6935     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6936     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6944     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6947     doc.ClearSelection2 True
6948     StartSketch "XY", Nothing, 0.0#
6949     p = LocalPoint(0.0#, 0.0#, 0.0#)
6950     q = p
6951     p(0) = p(0) - 0.01#
6952     p(1) = p(1) - 0.015#
6953     q(0) = q(0) + 0.01#
6954     q(1) = q(1) + 0.015#
6955     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6956     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6958     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6959     EndEntity
6960     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6961     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6962     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6964     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6966     doc.SketchManager.InsertSketch True
6967     Set feature = NewestFeature()
6968     Remember "0", feature
6969     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6972     doc.ClearSelection2 True
6973     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6975     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6977     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6978     Remember "1", feature
6979     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6982     doc.ClearSelection2 True
6983     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6984     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6985     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6993     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6996     doc.ClearSelection2 True
6997     StartSketch "XY", Nothing, 0.0#
6998     p = LocalPoint(0.0#, 0.0#, 0.0#)
6999     q = p
7000     p(0) = p(0) - 0.01#
7001     p(1) = p(1) - 0.015#
7002     q(0) = q(0) + 0.01#
7003     q(1) = q(1) + 0.015#
7004     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7005     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7007     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7008     EndEntity
7009     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7010     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7011     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7013     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7015     doc.SketchManager.InsertSketch True
7016     Set feature = NewestFeature()
7017     Remember "0", feature
7018     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7021     doc.ClearSelection2 True
7022     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7024     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7026     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7027     Remember "1", feature
7028     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
7029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7031     doc.ClearSelection2 True
7032     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
7033     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
7034     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7042     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7045     doc.ClearSelection2 True
7046     StartSketch "XY", Nothing, 0.0#
7047     p = LocalPoint(0.0#, 0.0#, 0.0#)
7048     q = p
7049     p(0) = p(0) - 0.01#
7050     p(1) = p(1) - 0.015#
7051     q(0) = q(0) + 0.01#
7052     q(1) = q(1) + 0.015#
7053     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7054     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7056     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7057     EndEntity
7058     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7059     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7060     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7062     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7064     doc.SketchManager.InsertSketch True
7065     Set feature = NewestFeature()
7066     Remember "0", feature
7067     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7070     doc.ClearSelection2 True
7071     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7073     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7075     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7076     Remember "1", feature
7077     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
7078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7080     doc.ClearSelection2 True
7081     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7083     doc.InsertFeatureShell 0.0015#, False
7084     Set feature = NewestFeature()
7085     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7087     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7088     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7099     doc.ClearSelection2 True
7100     StartSketch "XY", Nothing, 0.0#
7101     p = LocalPoint(0.0#, 0.0#, 0.0#)
7102     q = p
7103     p(0) = p(0) - 0.01#
7104     p(1) = p(1) - 0.015#
7105     q(0) = q(0) + 0.01#
7106     q(1) = q(1) + 0.015#
7107     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7108     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7110     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7111     EndEntity
7112     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7113     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7114     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7116     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7118     doc.SketchManager.InsertSketch True
7119     Set feature = NewestFeature()
7120     Remember "0", feature
7121     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7124     doc.ClearSelection2 True
7125     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7127     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7129     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7130     Remember "1", feature
7131     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7134     doc.ClearSelection2 True
7135     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7137     doc.InsertFeatureShell 0.002#, False
7138     Set feature = NewestFeature()
7139     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7141     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7142     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7153     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7156     doc.ClearSelection2 True
7157     StartSketch "XY", Nothing, 0.0#
7158     p = LocalPoint(0.0#, 0.0#, 0.0#)
7159     q = LocalPoint(0.06#, 0.04#, 0.0#)
7160     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7161     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7163     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7164     EndEntity
7165     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7166     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7167     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7169     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7171     doc.SketchManager.InsertSketch True
7172     Set feature = NewestFeature()
7173     Remember "0", feature
7174     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7177     doc.ClearSelection2 True
7178     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7180     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7182     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7183     Remember "1", feature
7184     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7187     doc.ClearSelection2 True
7188     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7189     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7191     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7192     Remember "hole", feature
7193     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7196     doc.ClearSelection2 True
7197     Set axis1 = WorldAxis(1, 0, 0)
7198     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7202     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7204     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7205     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7207     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7209     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7210     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7221     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7224     doc.ClearSelection2 True
7225     StartSketch "XY", Nothing, 0.0#
7226     p = LocalPoint(0.0#, 0.0#, 0.0#)
7227     q = LocalPoint(0.06#, 0.04#, 0.0#)
7228     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7229     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7231     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7232     EndEntity
7233     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7234     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7235     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7237     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7239     doc.SketchManager.InsertSketch True
7240     Set feature = NewestFeature()
7241     Remember "0", feature
7242     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7245     doc.ClearSelection2 True
7246     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7248     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7250     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7251     Remember "1", feature
7252     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7255     doc.ClearSelection2 True
7256     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7257     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7259     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7260     Remember "hole", feature
7261     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7264     doc.ClearSelection2 True
7265     Set axis1 = WorldAxis(1, 0, 0)
7266     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7270     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7272     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7273     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7275     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7277     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7278     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7287     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7290     doc.ClearSelection2 True
7291     StartSketch "XY", Nothing, 0.0#
7292     p = LocalPoint(0.0#, 0.0#, 0.0#)
7293     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7294     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7296     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7297     EndEntity
7298     Require segment, "Sketch entity creation failed"
7299     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7303     doc.SketchManager.InsertSketch True
7304     Set feature = NewestFeature()
7305     Remember "0", feature
7306     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7309     doc.ClearSelection2 True
7310     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7312     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7314     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7315     Remember "1", feature
7316     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7319     doc.ClearSelection2 True
7320     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7321     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7323     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7324     Remember "hole", feature
7325     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7328     doc.ClearSelection2 True
7329     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7331     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7333     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7334     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7336     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7338     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7339     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7348     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7351     doc.ClearSelection2 True
7352     StartSketch "XY", Nothing, 0.0#
7353     p = LocalPoint(0.0#, 0.0#, 0.0#)
7354     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7355     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7357     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7358     EndEntity
7359     Require segment, "Sketch entity creation failed"
7360     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7362     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7364     doc.SketchManager.InsertSketch True
7365     Set feature = NewestFeature()
7366     Remember "0", feature
7367     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7370     doc.ClearSelection2 True
7371     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7373     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7375     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7376     Remember "1", feature
7377     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7380     doc.ClearSelection2 True
7381     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7382     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7384     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7385     Remember "hole", feature
7386     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7389     doc.ClearSelection2 True
7390     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7392     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7394     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7395     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7397     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7399     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7400     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7408     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7411     doc.ClearSelection2 True
7412     StartSketch "XY", Nothing, 0.0#
7413     p = LocalPoint(0.0#, 0.0#, 0.0#)
7414     q = p
7415     p(0) = p(0) - 0.01#
7416     p(1) = p(1) - 0.015#
7417     q(0) = q(0) + 0.01#
7418     q(1) = q(1) + 0.015#
7419     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7420     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7422     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7423     EndEntity
7424     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7425     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7426     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7430     doc.SketchManager.InsertSketch True
7431     Set feature = NewestFeature()
7432     Remember "0", feature
7433     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7436     doc.ClearSelection2 True
7437     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7439     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7441     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7442     Remember "1", feature
7443     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7446     doc.ClearSelection2 True
7447     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7448     p = LocalPoint(0.0#, 0.015#, 0.005#)
7449     q = p
7450     p(0) = p(0) - 0.0025#
7451     p(1) = p(1) - 0.0025#
7452     q(0) = q(0) + 0.0025#
7453     q(1) = q(1) + 0.0025#
7454     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7455     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7457     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7458     EndEntity
7459     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7460     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7461     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7463     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7465     doc.SketchManager.InsertSketch True
7466     Set feature = NewestFeature()
7467     Remember "boss_profile", feature
7468     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7471     doc.ClearSelection2 True
7472     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7474     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7476     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7477     Remember "boss", feature
7478     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7481     doc.ClearSelection2 True
7482     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7484     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7486     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7487     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7489     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7491     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7492     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7500     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7503     doc.ClearSelection2 True
7504     StartSketch "XY", Nothing, 0.0#
7505     p = LocalPoint(0.0#, 0.0#, 0.0#)
7506     q = p
7507     p(0) = p(0) - 0.01#
7508     p(1) = p(1) - 0.015#
7509     q(0) = q(0) + 0.01#
7510     q(1) = q(1) + 0.015#
7511     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7512     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7514     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7515     EndEntity
7516     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7517     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7518     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7522     doc.SketchManager.InsertSketch True
7523     Set feature = NewestFeature()
7524     Remember "0", feature
7525     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7528     doc.ClearSelection2 True
7529     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7531     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7533     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7534     Remember "1", feature
7535     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7538     doc.ClearSelection2 True
7539     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7540     p = LocalPoint(0.0#, 0.015#, 0.005#)
7541     q = p
7542     p(0) = p(0) - 0.003#
7543     p(1) = p(1) - 0.0025#
7544     q(0) = q(0) + 0.003#
7545     q(1) = q(1) + 0.0025#
7546     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7547     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7549     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7550     EndEntity
7551     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7552     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7553     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7557     doc.SketchManager.InsertSketch True
7558     Set feature = NewestFeature()
7559     Remember "boss_profile", feature
7560     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7563     doc.ClearSelection2 True
7564     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7566     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7568     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7569     Remember "boss", feature
7570     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7573     doc.ClearSelection2 True
7574     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7576     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7578     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7579     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7581     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7583     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7584     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7593     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7596     doc.ClearSelection2 True
7597     StartSketch "XY", Nothing, 0.0#
7598     p = LocalPoint(0.0#, 0.0#, 0.0#)
7599     q = LocalPoint(0.03#, 0.0#, 0.0#)
7600     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7601     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7603     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7604     EndEntity
7605     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7607     segment.ConstructionGeometry = False
7608     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7609     p = LocalPoint(0.03#, 0.0#, 0.0#)
7610     q = LocalPoint(0.04#, 0.01#, 0.0#)
7611     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7613     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7615     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7616     EndEntity
7617     Require segment, "Sketch entity creation failed"
7618     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7619     p = LocalPoint(0.04#, 0.01#, 0.0#)
7620     q = LocalPoint(0.04#, 0.03#, 0.0#)
7621     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7622     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7624     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7625     EndEntity
7626     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7628     segment.ConstructionGeometry = False
7629     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7631     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7633     doc.SketchManager.InsertSketch True
7634     Set feature = NewestFeature()
7635     Remember "path", feature
7636     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7639     doc.ClearSelection2 True
7640     StartSketch "YZ", Nothing, 0.0#
7641     p = LocalPoint(0.0#, 0.0#, 0.0#)
7642     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7643     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7645     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7646     EndEntity
7647     Require segment, "Sketch entity creation failed"
7648     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7650     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7652     doc.SketchManager.InsertSketch True
7653     Set feature = NewestFeature()
7654     Remember "profile", feature
7655     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7658     doc.ClearSelection2 True
7659     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7661     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7662     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7664     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7666     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7667     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7676     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7679     doc.ClearSelection2 True
7680     StartSketch "XY", Nothing, 0.0#
7681     p = LocalPoint(0.0#, 0.0#, 0.0#)
7682     q = LocalPoint(0.03#, 0.0#, 0.0#)
7683     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7684     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7686     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7687     EndEntity
7688     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7690     segment.ConstructionGeometry = False
7691     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7692     p = LocalPoint(0.03#, 0.0#, 0.0#)
7693     q = LocalPoint(0.04#, 0.01#, 0.0#)
7694     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7695     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7696     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7698     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7699     EndEntity
7700     Require segment, "Sketch entity creation failed"
7701     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7702     p = LocalPoint(0.04#, 0.01#, 0.0#)
7703     q = LocalPoint(0.04#, 0.03#, 0.0#)
7704     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7705     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7707     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7708     EndEntity
7709     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7711     segment.ConstructionGeometry = False
7712     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7714     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7716     doc.SketchManager.InsertSketch True
7717     Set feature = NewestFeature()
7718     Remember "path", feature
7719     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7722     doc.ClearSelection2 True
7723     StartSketch "YZ", Nothing, 0.0#
7724     p = LocalPoint(0.0#, 0.0#, 0.0#)
7725     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7726     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7728     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7729     EndEntity
7730     Require segment, "Sketch entity creation failed"
7731     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7733     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7735     doc.SketchManager.InsertSketch True
7736     Set feature = NewestFeature()
7737     Remember "profile", feature
7738     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7741     doc.ClearSelection2 True
7742     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7744     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7745     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7747     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7749     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7750     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7759     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7762     doc.ClearSelection2 True
7763     StartSketch "XY", Nothing, 0.0#
7764     p = LocalPoint(0.0#, 0.0#, 0.0#)
7765     q = p
7766     p(0) = p(0) - 0.01#
7767     p(1) = p(1) - 0.01#
7768     q(0) = q(0) + 0.01#
7769     q(1) = q(1) + 0.01#
7770     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7771     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7773     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7774     EndEntity
7775     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7776     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7777     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7779     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7781     doc.SketchManager.InsertSketch True
7782     Set feature = NewestFeature()
7783     Remember "bottom", feature
7784     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7787     doc.ClearSelection2 True
7788     StartSketch "XY", Nothing, 0.03#
7789     p = LocalPoint(0.0#, 0.0#, 0.03#)
7790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7791     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7793     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7794     EndEntity
7795     Require segment, "Sketch entity creation failed"
7796     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7798     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7800     doc.SketchManager.InsertSketch True
7801     Set feature = NewestFeature()
7802     Remember "top", feature
7803     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7806     doc.ClearSelection2 True
7807     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7809     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7810     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7812     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7814     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7815     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7824     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7827     doc.ClearSelection2 True
7828     StartSketch "XY", Nothing, 0.0#
7829     p = LocalPoint(0.0#, 0.0#, 0.0#)
7830     q = p
7831     p(0) = p(0) - 0.01#
7832     p(1) = p(1) - 0.01#
7833     q(0) = q(0) + 0.01#
7834     q(1) = q(1) + 0.01#
7835     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7836     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7838     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7839     EndEntity
7840     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7841     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7842     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7844     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7846     doc.SketchManager.InsertSketch True
7847     Set feature = NewestFeature()
7848     Remember "bottom", feature
7849     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7852     doc.ClearSelection2 True
7853     StartSketch "XY", Nothing, 0.04#
7854     p = LocalPoint(0.0#, 0.0#, 0.04#)
7855     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7856     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7858     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7859     EndEntity
7860     Require segment, "Sketch entity creation failed"
7861     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7865     doc.SketchManager.InsertSketch True
7866     Set feature = NewestFeature()
7867     Remember "top", feature
7868     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7874     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7875     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7877     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7879     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7880     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7889     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7892     doc.ClearSelection2 True
7893     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7895     Set feature = doc.FirstFeature()
7896     Remember "0", feature
7897     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7900     doc.ClearSelection2 True
7901     StartSketch "XY", Nothing, 0.0#
7902     p = LocalPoint(0.0#, 0.0#, 0.0#)
7903     q = p
7904     p(0) = p(0) - 0.01#
7905     p(1) = p(1) - 0.015#
7906     q(0) = q(0) + 0.01#
7907     q(1) = q(1) + 0.015#
7908     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7909     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7911     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7912     EndEntity
7913     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7914     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7915     Set widthDimension = lastDimension
7916     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7920     doc.SketchManager.InsertSketch True
7921     Set feature = NewestFeature()
7922     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7923     Set widthDimension = Nothing
7924     Remember "1", feature
7925     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7928     doc.ClearSelection2 True
7929     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7931     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7933     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7934     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7936     Set display = feature.GetFirstDisplayDimension()
7937     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7939     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7940     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7949     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7952     doc.ClearSelection2 True
7953     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7955     Set feature = doc.FirstFeature()
7956     Remember "0", feature
7957     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7960     doc.ClearSelection2 True
7961     StartSketch "XY", Nothing, 0.0#
7962     p = LocalPoint(0.0#, 0.0#, 0.0#)
7963     q = p
7964     p(0) = p(0) - 0.0125#
7965     p(1) = p(1) - 0.015#
7966     q(0) = q(0) + 0.0125#
7967     q(1) = q(1) + 0.015#
7968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7969     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7971     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7972     EndEntity
7973     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7974     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7975     Set widthDimension = lastDimension
7976     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7978     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7980     doc.SketchManager.InsertSketch True
7981     Set feature = NewestFeature()
7982     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7983     Set widthDimension = Nothing
7984     Remember "1", feature
7985     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7988     doc.ClearSelection2 True
7989     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7991     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7993     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7994     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7996     Set display = feature.GetFirstDisplayDimension()
7997     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7999     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
8000     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8007     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
8008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8010     doc.ClearSelection2 True
8011     StartSketch "XY", Nothing, 0.015#
8012     p = LocalPoint(0.0#, 0.0#, 0.015#)
8013     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
8014     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8016     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8017     EndEntity
8018     Require segment, "Sketch entity creation failed"
8019     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8021     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8023     doc.SketchManager.InsertSketch True
8024     Set feature = NewestFeature()
8025     Remember "0", feature
8026     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8029     doc.ClearSelection2 True
8030     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8032     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8034     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8035     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8042     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
8043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8045     doc.ClearSelection2 True
8046     StartSketch "XY", Nothing, 0.02#
8047     p = LocalPoint(0.0#, 0.0#, 0.02#)
8048     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
8049     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8051     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
8052     EndEntity
8053     Require segment, "Sketch entity creation failed"
8054     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8058     doc.SketchManager.InsertSketch True
8059     Set feature = NewestFeature()
8060     Remember "0", feature
8061     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8064     doc.ClearSelection2 True
8065     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8067     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8069     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8070     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8078     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8081     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8083     doc.SketchManager.Insert3DSketch True
8084     p = Array(0.0#, 0.0#, 0.0#)
8085     q = Array(0.02#, 0.0#, 0.0#)
8086     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8087     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8089     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8090     EndEntity
8091     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8093     segment.ConstructionGeometry = False
8094     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8095     p = Array(0.02#, 0.0#, 0.0#)
8096     q = Array(0.02#, 0.02#, 0.01#)
8097     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8098     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8100     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8101     EndEntity
8102     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8104     segment.ConstructionGeometry = False
8105     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8107     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8109     doc.SketchManager.Insert3DSketch True
8110     Set feature = NewestFeature()
8111     Remember "path", feature
8112     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8115     doc.ClearSelection2 True
8116     StartSketch "YZ", Nothing, 0.0#
8117     p = LocalPoint(0.0#, 0.0#, 0.0#)
8118     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8119     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8121     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8122     EndEntity
8123     Require segment, "Sketch entity creation failed"
8124     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8126     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8128     doc.SketchManager.InsertSketch True
8129     Set feature = NewestFeature()
8130     Remember "profile", feature
8131     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8134     doc.ClearSelection2 True
8135     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8137     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8138     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8140     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8142     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8143     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8151     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8154     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8156     doc.SketchManager.Insert3DSketch True
8157     p = Array(0.0#, 0.0#, 0.0#)
8158     q = Array(0.02#, 0.0#, 0.0#)
8159     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8160     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8162     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8163     EndEntity
8164     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8166     segment.ConstructionGeometry = False
8167     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8168     p = Array(0.02#, 0.0#, 0.0#)
8169     q = Array(0.02#, 0.02#, 0.015#)
8170     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8171     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8173     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8174     EndEntity
8175     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8177     segment.ConstructionGeometry = False
8178     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8182     doc.SketchManager.Insert3DSketch True
8183     Set feature = NewestFeature()
8184     Remember "path", feature
8185     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8188     doc.ClearSelection2 True
8189     StartSketch "YZ", Nothing, 0.0#
8190     p = LocalPoint(0.0#, 0.0#, 0.0#)
8191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8192     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8194     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8195     EndEntity
8196     Require segment, "Sketch entity creation failed"
8197     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8199     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8201     doc.SketchManager.InsertSketch True
8202     Set feature = NewestFeature()
8203     Remember "profile", feature
8204     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8207     doc.ClearSelection2 True
8208     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8210     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8211     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8213     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8215     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8216     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
8236     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8260     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8263     doc.ClearSelection2 True
8264     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8266     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8268     doc.GraphicsRedraw2
8269     Set feature = lastFeature
8270     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8279     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8282     doc.ClearSelection2 True
8283     StartSketch "XY", Nothing, 0.0#
8284     p = LocalPoint(0.0#, 0.0#, 0.0#)
8285     q = p
8286     p(0) = p(0) - 0.01#
8287     p(1) = p(1) - 0.015#
8288     q(0) = q(0) + 0.01#
8289     q(1) = q(1) + 0.015#
8290     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8291     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8293     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8294     EndEntity
8295     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8296     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8297     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8301     doc.SketchManager.InsertSketch True
8302     Set feature = NewestFeature()
8303     Remember "0", feature
8304     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8307     doc.ClearSelection2 True
8308     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8310     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8312     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8313     Remember "1", feature
8314     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8317     doc.ClearSelection2 True
8318     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8320     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8322     doc.GraphicsRedraw2
8323     Set feature = lastFeature
8324     Remember "2", feature
8325     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8328     doc.ClearSelection2 True
8329     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8331     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8333     doc.GraphicsRedraw2
8334     Set feature = lastFeature
8335     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8342     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8345     doc.ClearSelection2 True
8346     StartSketch "XY", Nothing, 0.0#
8347     p = LocalPoint(0.0#, 0.0#, 0.0#)
8348     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
8349     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8351     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8352     EndEntity
8353     Require segment, "Sketch entity creation failed"
8354     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8356     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8358     doc.SketchManager.InsertSketch True
8359     Set feature = NewestFeature()
8360     Remember "0", feature
8361     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8364     doc.ClearSelection2 True
8365     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8367     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8369     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8370     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8378     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8381     doc.ClearSelection2 True
8382     StartSketch "XY", Nothing, 0.0#
8383     p = LocalPoint(0.0#, 0.0#, 0.0#)
8384     q = LocalPoint(0.1#, 0.06#, 0.0#)
8385     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8386     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8388     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8389     EndEntity
8390     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8391     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8392     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8394     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8396     doc.SketchManager.InsertSketch True
8397     Set feature = NewestFeature()
8398     Remember "0", feature
8399     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8402     doc.ClearSelection2 True
8403     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8404     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8412     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8415     doc.ClearSelection2 True
8416     StartSketch "XY", Nothing, 0.0#
8417     p = LocalPoint(0.0#, 0.0#, 0.0#)
8418     q = LocalPoint(0.1#, 0.06#, 0.0#)
8419     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8420     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8422     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8423     EndEntity
8424     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8425     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8426     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8430     doc.SketchManager.InsertSketch True
8431     Set feature = NewestFeature()
8432     Remember "0", feature
8433     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8436     doc.ClearSelection2 True
8437     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8438     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8447     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8450     doc.ClearSelection2 True
8451     StartSketch "XY", Nothing, 0.0#
8452     p = LocalPoint(0.0#, 0.0#, 0.0#)
8453     q = LocalPoint(0.1#, 0.06#, 0.0#)
8454     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8455     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8457     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8458     EndEntity
8459     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8460     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8461     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8463     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8465     doc.SketchManager.InsertSketch True
8466     Set feature = NewestFeature()
8467     Remember "0", feature
8468     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8471     doc.ClearSelection2 True
8472     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8473     Remember "1", feature
8474     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8477     doc.ClearSelection2 True
8478     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8479     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8480     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8489     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8492     doc.ClearSelection2 True
8493     StartSketch "XY", Nothing, 0.0#
8494     p = LocalPoint(0.0#, 0.0#, 0.0#)
8495     q = LocalPoint(0.1#, 0.06#, 0.0#)
8496     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8497     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8499     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8500     EndEntity
8501     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8502     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8503     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8505     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8507     doc.SketchManager.InsertSketch True
8508     Set feature = NewestFeature()
8509     Remember "0", feature
8510     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8513     doc.ClearSelection2 True
8514     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8515     Remember "1", feature
8516     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8519     doc.ClearSelection2 True
8520     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8521     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8522     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8531     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8534     doc.ClearSelection2 True
8535     StartSketch "XY", Nothing, 0.0#
8536     p = LocalPoint(0.0#, 0.0#, 0.0#)
8537     q = LocalPoint(0.1#, 0.06#, 0.0#)
8538     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8539     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8541     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8542     EndEntity
8543     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8544     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8545     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8549     doc.SketchManager.InsertSketch True
8550     Set feature = NewestFeature()
8551     Remember "0", feature
8552     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8555     doc.ClearSelection2 True
8556     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8557     Remember "1", feature
8558     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8561     doc.ClearSelection2 True
8562     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8563     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8564     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8573     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8576     doc.ClearSelection2 True
8577     StartSketch "XY", Nothing, 0.0#
8578     p = LocalPoint(0.0#, 0.0#, 0.0#)
8579     q = LocalPoint(0.1#, 0.06#, 0.0#)
8580     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8581     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8583     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8584     EndEntity
8585     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8586     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8587     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8589     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8591     doc.SketchManager.InsertSketch True
8592     Set feature = NewestFeature()
8593     Remember "0", feature
8594     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8597     doc.ClearSelection2 True
8598     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8599     Remember "1", feature
8600     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8601     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8603     doc.ClearSelection2 True
8604     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8605     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8606     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8615     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8618     doc.ClearSelection2 True
8619     StartSketch "XY", Nothing, 0.0#
8620     p = LocalPoint(0.0#, 0.0#, 0.0#)
8621     q = LocalPoint(0.1#, 0.06#, 0.0#)
8622     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8623     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8625     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8626     EndEntity
8627     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8628     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8629     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8631     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8633     doc.SketchManager.InsertSketch True
8634     Set feature = NewestFeature()
8635     Remember "0", feature
8636     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8639     doc.ClearSelection2 True
8640     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8641     Remember "1", feature
8642     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8645     doc.ClearSelection2 True
8646     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8647     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8648     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8658     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8661     doc.ClearSelection2 True
8662     StartSketch "XY", Nothing, 0.0#
8663     p = LocalPoint(0.0#, 0.0#, 0.0#)
8664     q = LocalPoint(0.1#, 0.06#, 0.0#)
8665     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8666     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8668     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8669     EndEntity
8670     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8671     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8672     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8676     doc.SketchManager.InsertSketch True
8677     Set feature = NewestFeature()
8678     Remember "0", feature
8679     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8682     doc.ClearSelection2 True
8683     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8684     Remember "1", feature
8685     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8688     doc.ClearSelection2 True
8689     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8690     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8691     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8692     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8702     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8705     doc.ClearSelection2 True
8706     StartSketch "XY", Nothing, 0.0#
8707     p = LocalPoint(0.0#, 0.0#, 0.0#)
8708     q = LocalPoint(0.1#, 0.06#, 0.0#)
8709     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8710     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8712     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8713     EndEntity
8714     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8715     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8716     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8720     doc.SketchManager.InsertSketch True
8721     Set feature = NewestFeature()
8722     Remember "0", feature
8723     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8726     doc.ClearSelection2 True
8727     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8728     Remember "1", feature
8729     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8732     doc.ClearSelection2 True
8733     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8734     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8735     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
8736     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8745     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8748     doc.ClearSelection2 True
8749     StartSketch "XY", Nothing, 0.0#
8750     p = LocalPoint(0.0#, 0.0#, 0.0#)
8751     q = LocalPoint(0.1#, 0.06#, 0.0#)
8752     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8753     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8755     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8756     EndEntity
8757     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8758     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8759     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8763     doc.SketchManager.InsertSketch True
8764     Set feature = NewestFeature()
8765     Remember "0", feature
8766     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8769     doc.ClearSelection2 True
8770     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8771     Remember "1", feature
8772     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8775     doc.ClearSelection2 True
8776     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8777     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#, 0)
8778     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8791     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8794     doc.ClearSelection2 True
8795     StartSketch "XY", Nothing, 0.0#
8796     p = LocalPoint(0.0#, 0.0#, 0.0#)
8797     q = LocalPoint(0.1#, 0.06#, 0.0#)
8798     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8799     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8801     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8802     EndEntity
8803     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8804     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8805     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8807     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8809     doc.SketchManager.InsertSketch True
8810     Set feature = NewestFeature()
8811     Remember "0", feature
8812     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8815     doc.ClearSelection2 True
8816     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8817     Remember "1", feature
8818     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 2, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""k_factor"": 0.3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8821     doc.ClearSelection2 True
8822     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8823     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)
8824     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8836     doc.ClearSelection2 True
8837     StartSketch "XY", Nothing, 0.0#
8838     p = LocalPoint(0.0#, 0.0#, 0.0#)
8839     q = LocalPoint(0.1#, 0.06#, 0.0#)
8840     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8841     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8843     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8844     EndEntity
8845     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8846     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8847     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8849     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8851     doc.SketchManager.InsertSketch True
8852     Set feature = NewestFeature()
8853     Remember "0", feature
8854     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8857     doc.ClearSelection2 True
8858     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8859     Remember "1", feature
8860     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8863     doc.ClearSelection2 True
8864     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8865     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8866     Set flangeEdges(0) = segment
8867     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8868     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8869     Set flangeEdges(1) = segment
8870     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8871     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8872     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8873     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8882     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8885     doc.ClearSelection2 True
8886     StartSketch "XY", Nothing, 0.0#
8887     p = LocalPoint(0.0#, 0.0#, 0.0#)
8888     q = LocalPoint(0.1#, 0.06#, 0.0#)
8889     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8890     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8892     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8893     EndEntity
8894     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8895     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8896     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8898     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8900     doc.SketchManager.InsertSketch True
8901     Set feature = NewestFeature()
8902     Remember "0", feature
8903     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8906     doc.ClearSelection2 True
8907     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8908     Remember "1", feature
8909     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8912     doc.ClearSelection2 True
8913     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8914     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8915     Set flangeEdges(0) = segment
8916     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8917     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8918     Set flangeEdges(1) = segment
8919     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8920     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8921     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8922     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8931     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8934     doc.ClearSelection2 True
8935     StartSketch "XY", Nothing, 0.0#
8936     p = LocalPoint(0.0#, 0.0#, 0.0#)
8937     q = LocalPoint(0.1#, 0.06#, 0.0#)
8938     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8939     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8941     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8942     EndEntity
8943     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8944     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8945     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8947     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8949     doc.SketchManager.InsertSketch True
8950     Set feature = NewestFeature()
8951     Remember "0", feature
8952     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8955     doc.ClearSelection2 True
8956     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8957     Remember "1", feature
8958     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8961     doc.ClearSelection2 True
8962     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8963     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8964     Set flangeEdges(0) = segment
8965     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8966     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8967     Set flangeEdges(1) = segment
8968     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8969     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
8970     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8971     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8980     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8983     doc.ClearSelection2 True
8984     StartSketch "XY", Nothing, 0.0#
8985     p = LocalPoint(0.0#, 0.0#, 0.0#)
8986     q = LocalPoint(0.1#, 0.06#, 0.0#)
8987     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8988     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8990     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8991     EndEntity
8992     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8993     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8994     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8996     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8998     doc.SketchManager.InsertSketch True
8999     Set feature = NewestFeature()
9000     Remember "0", feature
9001     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9004     doc.ClearSelection2 True
9005     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9006     Remember "1", feature
9007     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9010     doc.ClearSelection2 True
9011     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9012     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9013     Set flangeEdges(0) = segment
9014     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9015     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9016     Set flangeEdges(1) = segment
9017     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9018     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9019     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
9020     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9029     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9032     doc.ClearSelection2 True
9033     StartSketch "XY", Nothing, 0.0#
9034     p = LocalPoint(0.0#, 0.0#, 0.0#)
9035     q = LocalPoint(0.1#, 0.06#, 0.0#)
9036     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9037     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9039     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9040     EndEntity
9041     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9042     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9043     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9045     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9047     doc.SketchManager.InsertSketch True
9048     Set feature = NewestFeature()
9049     Remember "0", feature
9050     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9053     doc.ClearSelection2 True
9054     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9055     Remember "1", feature
9056     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9059     doc.ClearSelection2 True
9060     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9061     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9062     Set flangeEdges(0) = segment
9063     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9064     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9065     Set flangeEdges(1) = segment
9066     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9067     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#, 0)
9068     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
9069     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9078     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9081     doc.ClearSelection2 True
9082     StartSketch "XY", Nothing, 0.0#
9083     p = LocalPoint(0.0#, 0.0#, 0.0#)
9084     q = LocalPoint(0.1#, 0.06#, 0.0#)
9085     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9086     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9088     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9089     EndEntity
9090     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9091     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9092     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9094     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9096     doc.SketchManager.InsertSketch True
9097     Set feature = NewestFeature()
9098     Remember "0", feature
9099     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9102     doc.ClearSelection2 True
9103     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9104     Remember "1", feature
9105     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9108     doc.ClearSelection2 True
9109     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9110     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9111     Set flangeEdges(0) = segment
9112     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9113     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9114     Set flangeEdges(1) = segment
9115     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9116     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#, 0)
9117     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9118     Remember "2", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9130     doc.ClearSelection2 True
9131     StartSketch "XY", Nothing, 0.0#
9132     p = LocalPoint(0.0#, 0.0#, 0.0#)
9133     q = LocalPoint(0.1#, 0.06#, 0.0#)
9134     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9135     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9137     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9138     EndEntity
9139     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9140     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9141     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9143     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9145     doc.SketchManager.InsertSketch True
9146     Set feature = NewestFeature()
9147     Remember "0", feature
9148     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9151     doc.ClearSelection2 True
9152     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9153     Remember "1", feature
9154     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9157     doc.ClearSelection2 True
9158     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9159     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9160     Remember "2", feature
9161     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9164     doc.ClearSelection2 True
9165     p = Array(0.05#, 0.06#, 0.022#)
9166     p(2) = FlangeTop(p(2), 2, 1)
9167     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9168     Remember "3", feature
End Sub

Private Sub Build57()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9177     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9180     doc.ClearSelection2 True
9181     StartSketch "XY", Nothing, 0.0#
9182     p = LocalPoint(0.0#, 0.0#, 0.0#)
9183     q = LocalPoint(0.1#, 0.06#, 0.0#)
9184     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9185     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9187     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9188     EndEntity
9189     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9190     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9191     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9195     doc.SketchManager.InsertSketch True
9196     Set feature = NewestFeature()
9197     Remember "0", feature
9198     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9201     doc.ClearSelection2 True
9202     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9203     Remember "1", feature
9204     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9207     doc.ClearSelection2 True
9208     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9209     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9210     Remember "2", feature
9211     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9214     doc.ClearSelection2 True
9215     p = Array(0.05#, 0.06#, 0.022#)
9216     p(2) = FlangeTop(p(2), 2, 1)
9217     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9218     Remember "3", feature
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
9239     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9242     doc.ClearSelection2 True
9243     StartSketch "XY", Nothing, 0.0#
9244     p = LocalPoint(0.0#, 0.0#, 0.0#)
9245     q = LocalPoint(0.1#, 0.06#, 0.0#)
9246     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9247     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9249     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9250     EndEntity
9251     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9252     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9253     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9255     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9257     doc.SketchManager.InsertSketch True
9258     Set feature = NewestFeature()
9259     Remember "0", feature
9260     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9263     doc.ClearSelection2 True
9264     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9265     Remember "1", feature
9266     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9269     doc.ClearSelection2 True
9270     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9271     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9272     Remember "2", feature
9273     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9276     doc.ClearSelection2 True
9277     p = Array(0.05#, 0.06#, 0.022#)
9278     p(2) = FlangeTop(p(2), 2, 1)
9279     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9280     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9289     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9292     doc.ClearSelection2 True
9293     StartSketch "XY", Nothing, 0.0#
9294     p = LocalPoint(0.0#, 0.0#, 0.0#)
9295     q = LocalPoint(0.1#, 0.06#, 0.0#)
9296     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9297     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9299     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9300     EndEntity
9301     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9302     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9303     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9305     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9307     doc.SketchManager.InsertSketch True
9308     Set feature = NewestFeature()
9309     Remember "0", feature
9310     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9313     doc.ClearSelection2 True
9314     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9315     Remember "1", feature
9316     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9319     doc.ClearSelection2 True
9320     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9321     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)
9322     Remember "2", feature
9323     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9326     doc.ClearSelection2 True
9327     p = Array(0.05#, 0.06#, 0.022#)
9328     p(2) = FlangeTop(p(2), 2, 1)
9329     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9330     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9339     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
9343     StartSketch "XY", Nothing, 0.0#
9344     p = LocalPoint(0.0#, 0.0#, 0.0#)
9345     q = LocalPoint(0.1#, 0.06#, 0.0#)
9346     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9347     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9349     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9350     EndEntity
9351     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9352     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9353     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9355     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9357     doc.SketchManager.InsertSketch True
9358     Set feature = NewestFeature()
9359     Remember "0", feature
9360     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9363     doc.ClearSelection2 True
9364     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9365     Remember "1", feature
9366     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9369     doc.ClearSelection2 True
9370     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9371     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9372     Set flangeEdges(0) = segment
9373     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9374     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9375     Set flangeEdges(1) = segment
9376     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9377     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#, 0)
9378     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9379     Remember "2", feature
9380     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9383     doc.ClearSelection2 True
9384     Set feature = FoldedFlatPattern()
9385     Remember "3", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9394     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9397     doc.ClearSelection2 True
9398     StartSketch "XY", Nothing, 0.0#
9399     p = LocalPoint(0.0#, 0.0#, 0.0#)
9400     q = LocalPoint(0.1#, 0.06#, 0.0#)
9401     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9402     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9404     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9405     EndEntity
9406     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9407     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9408     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9410     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9412     doc.SketchManager.InsertSketch True
9413     Set feature = NewestFeature()
9414     Remember "0", feature
9415     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9418     doc.ClearSelection2 True
9419     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9420     Remember "1", feature
9421     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9424     doc.ClearSelection2 True
9425     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9426     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#, 0)
9427     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9436     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9439     doc.ClearSelection2 True
9440     StartSketch "XY", Nothing, 0.0#
9441     p = LocalPoint(0.0#, 0.0#, 0.0#)
9442     q = LocalPoint(0.1#, 0.06#, 0.0#)
9443     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9444     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9446     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9447     EndEntity
9448     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9449     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9450     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9452     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9454     doc.SketchManager.InsertSketch True
9455     Set feature = NewestFeature()
9456     Remember "0", feature
9457     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9460     doc.ClearSelection2 True
9461     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9462     Remember "1", feature
9463     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9466     doc.ClearSelection2 True
9467     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9468     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
9469     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9478     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9481     doc.ClearSelection2 True
9482     StartSketch "XY", Nothing, 0.0#
9483     p = LocalPoint(0.0#, 0.0#, 0.0#)
9484     q = LocalPoint(0.1#, 0.06#, 0.0#)
9485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9486     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9488     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9489     EndEntity
9490     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9491     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9492     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9496     doc.SketchManager.InsertSketch True
9497     Set feature = NewestFeature()
9498     Remember "0", feature
9499     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9502     doc.ClearSelection2 True
9503     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9504     Remember "1", feature
9505     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
9509     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9510     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#, 0)
9511     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9520     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9523     doc.ClearSelection2 True
9524     StartSketch "XY", Nothing, 0.0#
9525     p = LocalPoint(0.0#, 0.0#, 0.0#)
9526     q = LocalPoint(0.1#, 0.06#, 0.0#)
9527     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9528     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9530     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9531     EndEntity
9532     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9533     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9534     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9536     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9538     doc.SketchManager.InsertSketch True
9539     Set feature = NewestFeature()
9540     Remember "0", feature
9541     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9544     doc.ClearSelection2 True
9545     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9546     Remember "1", feature
9547     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9550     doc.ClearSelection2 True
9551     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9552     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0)
9553     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9561     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9564     doc.ClearSelection2 True
9565     StartSketch "XY", Nothing, 0.0#
9566     p = LocalPoint(0.0#, 0.0#, 0.0#)
9567     q = LocalPoint(0.1#, 0.06#, 0.0#)
9568     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9569     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9571     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9572     EndEntity
9573     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9574     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9575     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9579     doc.SketchManager.InsertSketch True
9580     Set feature = NewestFeature()
9581     Remember "0", feature
9582     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9585     doc.ClearSelection2 True
9586     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9587     Remember "1", feature
9588     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9593     doc.ClearSelection2 True
9594     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9595     Set feature = BreakCornerFeature(0.003#)
9596     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9604     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9607     doc.ClearSelection2 True
9608     StartSketch "XY", Nothing, 0.0#
9609     p = LocalPoint(0.0#, 0.0#, 0.0#)
9610     q = LocalPoint(0.1#, 0.06#, 0.0#)
9611     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9612     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9614     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9615     EndEntity
9616     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9617     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9618     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9620     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9622     doc.SketchManager.InsertSketch True
9623     Set feature = NewestFeature()
9624     Remember "0", feature
9625     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9628     doc.ClearSelection2 True
9629     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9630     Remember "1", feature
9631     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9636     doc.ClearSelection2 True
9637     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9638     Set feature = BreakCornerFeature(0.005#)
9639     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9647     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9650     doc.ClearSelection2 True
9651     StartSketch "XY", Nothing, 0.0#
9652     p = LocalPoint(0.0#, 0.0#, 0.0#)
9653     q = LocalPoint(0.1#, 0.06#, 0.0#)
9654     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9655     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9657     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9658     EndEntity
9659     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9660     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9661     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9663     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9665     doc.SketchManager.InsertSketch True
9666     Set feature = NewestFeature()
9667     Remember "0", feature
9668     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9671     doc.ClearSelection2 True
9672     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9673     Remember "1", feature
9674     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9677     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9679     doc.ClearSelection2 True
9680     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9681     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9682     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9683     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9684     Set feature = BreakCornerFeature(0.003#)
9685     Remember "2", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9694     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9697     doc.ClearSelection2 True
9698     StartSketch "XY", Nothing, 0.0#
9699     p = LocalPoint(0.0#, 0.0#, 0.0#)
9700     q = LocalPoint(0.1#, 0.06#, 0.0#)
9701     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9702     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9704     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9705     EndEntity
9706     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9707     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9708     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9710     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9712     doc.SketchManager.InsertSketch True
9713     Set feature = NewestFeature()
9714     Remember "0", feature
9715     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9718     doc.ClearSelection2 True
9719     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9720     Remember "1", feature
9721     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9724     doc.ClearSelection2 True
9725     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9726     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9728     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9729     Remember "hole", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9740     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9743     doc.ClearSelection2 True
9744     StartSketch "XY", Nothing, 0.0#
9745     p = LocalPoint(0.0#, 0.0#, 0.0#)
9746     q = LocalPoint(0.1#, 0.06#, 0.0#)
9747     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9748     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9750     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9751     EndEntity
9752     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9753     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9754     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9756     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9758     doc.SketchManager.InsertSketch True
9759     Set feature = NewestFeature()
9760     Remember "0", feature
9761     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9764     doc.ClearSelection2 True
9765     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9766     Remember "1", feature
9767     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9770     doc.ClearSelection2 True
9771     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9772     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9774     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9775     Remember "hole", feature
9776     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9779     doc.ClearSelection2 True
9780     Set axis1 = WorldAxis(1, 0, 0)
9781     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9783     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9785     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9787     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9788     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9790     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9792     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9793     Remember "pattern", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9804     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     StartSketch "XY", Nothing, 0.0#
9809     p = LocalPoint(0.0#, 0.0#, 0.0#)
9810     q = LocalPoint(0.1#, 0.06#, 0.0#)
9811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9812     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9814     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9815     EndEntity
9816     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9817     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9818     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9820     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9822     doc.SketchManager.InsertSketch True
9823     Set feature = NewestFeature()
9824     Remember "0", feature
9825     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9828     doc.ClearSelection2 True
9829     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9830     Remember "1", feature
9831     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9834     doc.ClearSelection2 True
9835     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9836     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9838     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9839     Remember "hole", feature
9840     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9843     doc.ClearSelection2 True
9844     Set axis1 = WorldAxis(1, 0, 0)
9845     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9849     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9851     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9852     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9854     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9856     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9857     Remember "pattern", feature
9858     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9861     doc.ClearSelection2 True
9862     Set feature = ReferencePlane("YZ", 0.05#)
9863     Remember "4", feature
9864     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9867     doc.ClearSelection2 True
9868     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9870     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9872     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9873     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9875     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9876     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9878     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9880     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9881     Remember "5", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9892     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9895     doc.ClearSelection2 True
9896     StartSketch "XY", Nothing, 0.0#
9897     p = LocalPoint(0.0#, 0.0#, 0.0#)
9898     q = LocalPoint(0.1#, 0.06#, 0.0#)
9899     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9913     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9916     doc.ClearSelection2 True
9917     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9918     Remember "1", feature
9919     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9922     doc.ClearSelection2 True
9923     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9924     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9926     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9927     Remember "hole", feature
9928     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9931     doc.ClearSelection2 True
9932     Set axis1 = WorldAxis(1, 0, 0)
9933     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9935     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9937     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9939     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9940     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9942     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9944     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9945     Remember "pattern", feature
9946     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9949     doc.ClearSelection2 True
9950     Set feature = ReferencePlane("YZ", 0.05#)
9951     Remember "4", feature
9952     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9955     doc.ClearSelection2 True
9956     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9960     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9961     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9963     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9964     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9966     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9968     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9969     Remember "5", feature
9970     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9973     doc.ClearSelection2 True
9974     Set feature = FoldedFlatPattern()
9975     Remember "6", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9981     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9984     doc.ClearSelection2 True
9985     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9986     Set feature = InsertComponent("P01a", "block", transform, True)
9987     Remember "0", feature
9988     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9991     doc.ClearSelection2 True
9992     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9993     Set feature = InsertComponent("P02a", "ring", transform, False)
9994     Remember "1", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
10000     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10003     doc.ClearSelection2 True
10004     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10005     Set feature = InsertComponent("P01a", "block", transform, True)
10006     Remember "0", feature
10007     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10010     doc.ClearSelection2 True
10011     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10012     Set feature = InsertComponent("P02a", "ring", transform, False)
10013     Remember "1", feature
10014     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
10015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10017     doc.ClearSelection2 True
10018     Set feature = components("block")
10019     Ground feature, False
10020     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
10026     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10029     doc.ClearSelection2 True
10030     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10031     Set feature = InsertComponent("P01a", "block", transform, True)
10032     Remember "0", feature
10033     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10036     doc.ClearSelection2 True
10037     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10038     Set feature = InsertComponent("P02a", "ring", transform, False)
10039     Remember "1", feature
10040     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
10041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10043     doc.ClearSelection2 True
10044     Set feature = components("ring")
10045     Ground feature, True
10046     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
10052     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10055     doc.ClearSelection2 True
10056     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10057     Set feature = InsertComponent("P01a", "block", transform, True)
10058     Remember "0", feature
10059     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10062     doc.ClearSelection2 True
10063     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10064     Set feature = InsertComponent("P02a", "ring", transform, False)
10065     Remember "1", feature
10066     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
10067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10069     doc.ClearSelection2 True
10070     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
10072     feature.Visible = 0
10073     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
10079     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10082     doc.ClearSelection2 True
10083     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10084     Set feature = InsertComponent("P01a", "block", transform, True)
10085     Remember "0", feature
10086     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10089     doc.ClearSelection2 True
10090     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10091     Set feature = InsertComponent("P02a", "ring", transform, False)
10092     Remember "1", feature
10093     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
10094     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10096     doc.ClearSelection2 True
10097     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
10099     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
10100     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10106     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10109     doc.ClearSelection2 True
10110     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10111     Set feature = InsertComponent("P01a", "block", transform, True)
10112     Remember "0", feature
10113     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10116     doc.ClearSelection2 True
10117     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10118     Set feature = InsertComponent("P02a", "ring", transform, False)
10119     Remember "1", feature
10120     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10123     doc.ClearSelection2 True
10124     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10126     doc.ClearSelection2 True
10127     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10128     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10129     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10130     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10136     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10139     doc.ClearSelection2 True
10140     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10141     Set feature = InsertComponent("P01a", "block", transform, True)
10142     Remember "0", feature
10143     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10146     doc.ClearSelection2 True
10147     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10148     Set feature = InsertComponent("P02a", "ring", transform, False)
10149     Remember "1", feature
10150     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10153     doc.ClearSelection2 True
10154     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10156     doc.ClearSelection2 True
10157     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10158     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10159     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10160     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10166     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10169     doc.ClearSelection2 True
10170     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10171     Set feature = InsertComponent("P01a", "block", transform, True)
10172     Remember "0", feature
10173     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10176     doc.ClearSelection2 True
10177     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10178     Set feature = InsertComponent("P02a", "ring", transform, False)
10179     Remember "1", feature
10180     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10183     doc.ClearSelection2 True
10184     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10186     doc.ClearSelection2 True
10187     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10188     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10189     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10190     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10196     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10199     doc.ClearSelection2 True
10200     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10201     Set feature = InsertComponent("P01a", "block", transform, True)
10202     Remember "0", feature
10203     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10206     doc.ClearSelection2 True
10207     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10208     Set feature = InsertComponent("P02a", "ring", transform, False)
10209     Remember "1", feature
10210     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10213     doc.ClearSelection2 True
10214     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10216     doc.ClearSelection2 True
10217     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10218     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10219     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10220     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10226     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10229     doc.ClearSelection2 True
10230     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10231     Set feature = InsertComponent("P01a", "block", transform, True)
10232     Remember "0", feature
10233     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10236     doc.ClearSelection2 True
10237     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10238     Set feature = InsertComponent("P02a", "ring", transform, False)
10239     Remember "1", feature
10240     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10243     doc.ClearSelection2 True
10244     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10246     doc.ClearSelection2 True
10247     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10248     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10249     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10250     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10256     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10259     doc.ClearSelection2 True
10260     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10261     Set feature = InsertComponent("P01a", "block", transform, True)
10262     Remember "0", feature
10263     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10266     doc.ClearSelection2 True
10267     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10268     Set feature = InsertComponent("P02a", "ring", transform, False)
10269     Remember "1", feature
10270     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10273     doc.ClearSelection2 True
10274     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10276     doc.ClearSelection2 True
10277     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10278     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10279     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10280     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10286     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10289     doc.ClearSelection2 True
10290     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10291     Set feature = InsertComponent("P03a", "P03a", transform, True)
10292     Remember "0", feature
10293     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10296     doc.ClearSelection2 True
10297     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10298     Set feature = InsertComponent("P16a", "P16a", transform, False)
10299     Remember "1", feature
10300     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10303     doc.ClearSelection2 True
10304     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10306     doc.ClearSelection2 True
10307     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10308     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10309     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10310     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10312     doc.ClearSelection2 True
10313     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10314     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10315     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10316     Remember "2", feature
End Sub

Private Sub Build87()
    Dim feature As Object
    Dim transform As Variant
10322     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10325     doc.ClearSelection2 True
10326     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10327     Set feature = InsertComponent("P03a", "P03a", transform, True)
10328     Remember "0", feature
10329     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10332     doc.ClearSelection2 True
10333     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10334     Set feature = InsertComponent("P16a", "P16a", transform, False)
10335     Remember "1", feature
10336     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10339     doc.ClearSelection2 True
10340     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10342     doc.ClearSelection2 True
10343     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10344     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10345     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10346     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10348     doc.ClearSelection2 True
10349     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10350     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10351     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10352     Remember "2", feature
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
10364     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10367     doc.ClearSelection2 True
10368     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10369     Set feature = InsertComponent("P01a", "P01a", transform, True)
10370     Remember "0", feature
10371     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10372     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10374     doc.ClearSelection2 True
10375     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10376     Set feature = InsertComponent("P16a", "P16a", transform, False)
10377     Remember "1", feature
10378     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10381     doc.ClearSelection2 True
10382     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10383     tangentTry = 0
10384     tangentAlign = 1
10385     tangentLog = ""
10386     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10388         doc.ClearSelection2 True
10389         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10390         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10391         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10392         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10393         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10394         If tangentOk Then Exit Do
10395         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10396         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10398         doc.EditUndo2 1
10399         tangentAlign = 1 - tangentAlign
10400         tangentTry = tangentTry + 1
    Loop
10402     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10403     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10404     Remember "2", feature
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
10416     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10419     doc.ClearSelection2 True
10420     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10421     Set feature = InsertComponent("P01a", "P01a", transform, True)
10422     Remember "0", feature
10423     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10426     doc.ClearSelection2 True
10427     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10428     Set feature = InsertComponent("P16a", "P16a", transform, False)
10429     Remember "1", feature
10430     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10433     doc.ClearSelection2 True
10434     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10435     tangentTry = 0
10436     tangentAlign = 0
10437     tangentLog = ""
10438     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10440         doc.ClearSelection2 True
10441         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10442         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10443         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10444         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10445         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10446         If tangentOk Then Exit Do
10447         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10448         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10450         doc.EditUndo2 1
10451         tangentAlign = 1 - tangentAlign
10452         tangentTry = tangentTry + 1
    Loop
10454     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10455     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10456     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10465     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10468     doc.ClearSelection2 True
10469     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10470     Set feature = InsertComponent("P01a", "block", transform, True)
10471     Remember "0", feature
10472     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10475     doc.ClearSelection2 True
10476     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10477     Set feature = InsertComponent("P02a", "ring", transform, False)
10478     Remember "1", feature
10479     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10482     doc.ClearSelection2 True
10483     Set axis1 = WorldAxis(1, 0, 0)
10484     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10486     doc.ClearSelection2 True
10487     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10489     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10491     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10493     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10495     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10497     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10499     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10500     Remember "2", feature
End Sub

Private Sub Build91()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10509     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10512     doc.ClearSelection2 True
10513     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10514     Set feature = InsertComponent("P01a", "block", transform, True)
10515     Remember "0", feature
10516     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10519     doc.ClearSelection2 True
10520     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10521     Set feature = InsertComponent("P02a", "ring", transform, False)
10522     Remember "1", feature
10523     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10526     doc.ClearSelection2 True
10527     Set axis1 = WorldAxis(1, 0, 0)
10528     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10530     doc.ClearSelection2 True
10531     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10533     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10535     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10537     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10539     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10541     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10543     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10544     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10550     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10553     doc.ClearSelection2 True
10554     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10555     Set feature = InsertComponent("P01a", "block", transform, True)
10556     Remember "0", feature
10557     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10558     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10560     doc.ClearSelection2 True
10561     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10562     Set feature = InsertComponent("P02a", "ring", transform, False)
10563     Remember "1", feature
10564     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10567     doc.ClearSelection2 True
10568     AddConfigurationState "second", Array("ring"), "master"
10569     Set feature = lastFeature
10570     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10576     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10579     doc.ClearSelection2 True
10580     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10581     Set feature = InsertComponent("P01a", "block", transform, True)
10582     Remember "0", feature
10583     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10586     doc.ClearSelection2 True
10587     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10588     Set feature = InsertComponent("P02a", "ring", transform, False)
10589     Remember "1", feature
10590     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10593     doc.ClearSelection2 True
10594     AddConfigurationState "second", Array("ring"), "second"
10595     Set feature = lastFeature
10596     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10602     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10605     doc.ClearSelection2 True
10606     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10607     Set feature = InsertComponent("P01a", "block", transform, True)
10608     Remember "0", feature
10609     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10612     doc.ClearSelection2 True
10613     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10614     Set feature = InsertComponent("P02a", "ring", transform, False)
10615     Remember "1", feature
10616     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10619     doc.ClearSelection2 True
10620     AddDisplayStateState "View1", Array("ring"), "Default"
10621     Set feature = lastFeature
10622     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim transform As Variant
10628     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10631     doc.ClearSelection2 True
10632     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10633     Set feature = InsertComponent("P01a", "block", transform, True)
10634     Remember "0", feature
10635     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10638     doc.ClearSelection2 True
10639     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10640     Set feature = InsertComponent("P02a", "ring", transform, False)
10641     Remember "1", feature
10642     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10645     doc.ClearSelection2 True
10646     AddDisplayStateState "View1", Array("ring"), "View1"
10647     Set feature = lastFeature
10648     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10655     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10658     doc.ClearSelection2 True
10659     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10660     Set feature = InsertComponent("P01a", "block", transform, True)
10661     Remember "0", feature
10662     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10665     doc.ClearSelection2 True
10666     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10667     Set feature = InsertComponent("P02a", "ring", transform, False)
10668     Remember "1", feature
10669     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10672     doc.ClearSelection2 True
10673     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10675     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10677     doc.GraphicsRedraw2
10678     Set feature = lastFeature
10679     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10686     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10689     doc.ClearSelection2 True
10690     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10691     Set feature = InsertComponent("P01a", "block", transform, True)
10692     Remember "0", feature
10693     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10696     doc.ClearSelection2 True
10697     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10698     Set feature = InsertComponent("P02a", "ring", transform, False)
10699     Remember "1", feature
10700     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10703     doc.ClearSelection2 True
10704     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10706     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10708     doc.GraphicsRedraw2
10709     Set feature = lastFeature
10710     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10717     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10720     doc.ClearSelection2 True
10721     StartSketch "XZ", Nothing, 0.0#
10722     p = LocalPoint(0.0#, 0.0#, 0.0#)
10723     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10724     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10726     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10727     EndEntity
10728     Require segment, "Sketch entity creation failed"
10729     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10731     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10733     doc.SketchManager.InsertSketch True
10734     Set feature = NewestFeature()
10735     Remember "axis_circle", feature
10736     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10739     doc.ClearSelection2 True
10740     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10741     Remember "curve", feature
10742     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10745     doc.ClearSelection2 True
10746     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10747     Remember "profile_plane", feature
10748     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10751     doc.ClearSelection2 True
10752     StartSketchOnFeature Ref("profile_plane")
10753     VerifyProfilePlane
10754     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10755     ProfileCentre p
10756     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10757     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10759     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10760     EndEntity
10761     Require segment, "Sketch entity creation failed"
10762     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10763     PierceCircle segment, Ref("curve")
10764     profileCircleRadius = 0.001#
10765     DiagCircleCentre segment
10766     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10768     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10770     doc.SketchManager.InsertSketch True
10771     Set feature = NewestFeature()
10772     Remember "profile", feature
10773     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10776     doc.ClearSelection2 True
10777     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10778     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10785     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10788     doc.ClearSelection2 True
10789     StartSketch "XZ", Nothing, 0.0#
10790     p = LocalPoint(0.0#, 0.0#, 0.0#)
10791     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10792     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10794     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10795     EndEntity
10796     Require segment, "Sketch entity creation failed"
10797     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10799     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10801     doc.SketchManager.InsertSketch True
10802     Set feature = NewestFeature()
10803     Remember "axis_circle", feature
10804     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10807     doc.ClearSelection2 True
10808     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10809     Remember "curve", feature
10810     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10813     doc.ClearSelection2 True
10814     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10815     Remember "profile_plane", feature
10816     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10819     doc.ClearSelection2 True
10820     StartSketchOnFeature Ref("profile_plane")
10821     VerifyProfilePlane
10822     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10823     ProfileCentre p
10824     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10825     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10827     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10828     EndEntity
10829     Require segment, "Sketch entity creation failed"
10830     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10831     PierceCircle segment, Ref("curve")
10832     profileCircleRadius = 0.001#
10833     DiagCircleCentre segment
10834     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10836     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10838     doc.SketchManager.InsertSketch True
10839     Set feature = NewestFeature()
10840     Remember "profile", feature
10841     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10844     doc.ClearSelection2 True
10845     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10846     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10853     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10856     doc.ClearSelection2 True
10857     StartSketch "XZ", Nothing, 0.0#
10858     p = LocalPoint(0.0#, 0.0#, 0.0#)
10859     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10860     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10862     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10863     EndEntity
10864     Require segment, "Sketch entity creation failed"
10865     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10867     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10869     doc.SketchManager.InsertSketch True
10870     Set feature = NewestFeature()
10871     Remember "axis_circle", feature
10872     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10875     doc.ClearSelection2 True
10876     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10877     Remember "curve", feature
10878     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10881     doc.ClearSelection2 True
10882     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10883     Remember "profile_plane", feature
10884     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10887     doc.ClearSelection2 True
10888     StartSketchOnFeature Ref("profile_plane")
10889     VerifyProfilePlane
10890     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10891     ProfileCentre p
10892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10893     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10895     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10896     EndEntity
10897     Require segment, "Sketch entity creation failed"
10898     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10899     PierceCircle segment, Ref("curve")
10900     profileCircleRadius = 0.001#
10901     DiagCircleCentre segment
10902     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10906     doc.SketchManager.InsertSketch True
10907     Set feature = NewestFeature()
10908     Remember "profile", feature
10909     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10912     doc.ClearSelection2 True
10913     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10914     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10921     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10924     doc.ClearSelection2 True
10925     StartSketch "XZ", Nothing, 0.0#
10926     p = LocalPoint(0.0#, 0.0#, 0.0#)
10927     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10928     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10930     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10931     EndEntity
10932     Require segment, "Sketch entity creation failed"
10933     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10935     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10937     doc.SketchManager.InsertSketch True
10938     Set feature = NewestFeature()
10939     Remember "axis_circle", feature
10940     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10943     doc.ClearSelection2 True
10944     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10945     Remember "curve", feature
10946     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10949     doc.ClearSelection2 True
10950     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10951     Remember "profile_plane", feature
10952     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10955     doc.ClearSelection2 True
10956     StartSketchOnFeature Ref("profile_plane")
10957     VerifyProfilePlane
10958     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10959     ProfileCentre p
10960     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10961     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10963     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10964     EndEntity
10965     Require segment, "Sketch entity creation failed"
10966     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10967     PierceCircle segment, Ref("curve")
10968     profileCircleRadius = 0.001#
10969     DiagCircleCentre segment
10970     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10972     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10974     doc.SketchManager.InsertSketch True
10975     Set feature = NewestFeature()
10976     Remember "profile", feature
10977     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10980     doc.ClearSelection2 True
10981     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10982     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10989     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10992     doc.ClearSelection2 True
10993     StartSketch "XZ", Nothing, 0.0#
10994     p = LocalPoint(0.0#, 0.0#, 0.0#)
10995     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10996     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10998     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10999     EndEntity
11000     Require segment, "Sketch entity creation failed"
11001     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11003     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11005     doc.SketchManager.InsertSketch True
11006     Set feature = NewestFeature()
11007     Remember "axis_circle", feature
11008     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11011     doc.ClearSelection2 True
11012     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
11013     Remember "curve", feature
11014     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11017     doc.ClearSelection2 True
11018     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11019     Remember "profile_plane", feature
11020     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11023     doc.ClearSelection2 True
11024     StartSketchOnFeature Ref("profile_plane")
11025     VerifyProfilePlane
11026     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11027     ProfileCentre p
11028     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11029     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11031     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11032     EndEntity
11033     Require segment, "Sketch entity creation failed"
11034     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11035     PierceCircle segment, Ref("curve")
11036     profileCircleRadius = 0.001#
11037     DiagCircleCentre segment
11038     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11040     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11042     doc.SketchManager.InsertSketch True
11043     Set feature = NewestFeature()
11044     Remember "profile", feature
11045     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11048     doc.ClearSelection2 True
11049     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11050     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11057     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11060     doc.ClearSelection2 True
11061     StartSketch "XZ", Nothing, 0.0#
11062     p = LocalPoint(0.0#, 0.0#, 0.0#)
11063     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11064     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11066     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11067     EndEntity
11068     Require segment, "Sketch entity creation failed"
11069     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11071     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11073     doc.SketchManager.InsertSketch True
11074     Set feature = NewestFeature()
11075     Remember "axis_circle", feature
11076     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11079     doc.ClearSelection2 True
11080     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
11081     Remember "curve", feature
11082     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11085     doc.ClearSelection2 True
11086     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11087     Remember "profile_plane", feature
11088     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11091     doc.ClearSelection2 True
11092     StartSketchOnFeature Ref("profile_plane")
11093     VerifyProfilePlane
11094     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11095     ProfileCentre p
11096     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11097     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11099     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11100     EndEntity
11101     Require segment, "Sketch entity creation failed"
11102     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11103     PierceCircle segment, Ref("curve")
11104     profileCircleRadius = 0.001#
11105     DiagCircleCentre segment
11106     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11110     doc.SketchManager.InsertSketch True
11111     Set feature = NewestFeature()
11112     Remember "profile", feature
11113     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11116     doc.ClearSelection2 True
11117     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11118     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11125     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11128     doc.ClearSelection2 True
11129     StartSketch "XZ", Nothing, 0.0#
11130     p = LocalPoint(0.0#, 0.0#, 0.0#)
11131     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11132     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11134     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11135     EndEntity
11136     Require segment, "Sketch entity creation failed"
11137     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11139     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11141     doc.SketchManager.InsertSketch True
11142     Set feature = NewestFeature()
11143     Remember "axis_circle", feature
11144     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
11145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11147     doc.ClearSelection2 True
11148     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
11149     Remember "curve", feature
11150     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11153     doc.ClearSelection2 True
11154     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11155     Remember "profile_plane", feature
11156     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11159     doc.ClearSelection2 True
11160     StartSketchOnFeature Ref("profile_plane")
11161     VerifyProfilePlane
11162     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11163     ProfileCentre p
11164     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11165     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11167     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11168     EndEntity
11169     Require segment, "Sketch entity creation failed"
11170     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11171     PierceCircle segment, Ref("curve")
11172     profileCircleRadius = 0.001#
11173     DiagCircleCentre segment
11174     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11176     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11178     doc.SketchManager.InsertSketch True
11179     Set feature = NewestFeature()
11180     Remember "profile", feature
11181     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11184     doc.ClearSelection2 True
11185     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11186     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11193     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11196     doc.ClearSelection2 True
11197     StartSketch "XZ", Nothing, 0.0#
11198     p = LocalPoint(0.0#, 0.0#, 0.0#)
11199     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11200     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11202     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11203     EndEntity
11204     Require segment, "Sketch entity creation failed"
11205     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11207     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11209     doc.SketchManager.InsertSketch True
11210     Set feature = NewestFeature()
11211     Remember "axis_circle", feature
11212     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11215     doc.ClearSelection2 True
11216     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
11217     Remember "curve", feature
11218     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11221     doc.ClearSelection2 True
11222     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11223     Remember "profile_plane", feature
11224     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11227     doc.ClearSelection2 True
11228     StartSketchOnFeature Ref("profile_plane")
11229     VerifyProfilePlane
11230     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11231     ProfileCentre p
11232     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11233     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11235     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11236     EndEntity
11237     Require segment, "Sketch entity creation failed"
11238     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11239     PierceCircle segment, Ref("curve")
11240     profileCircleRadius = 0.001#
11241     DiagCircleCentre segment
11242     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11244     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11246     doc.SketchManager.InsertSketch True
11247     Set feature = NewestFeature()
11248     Remember "profile", feature
11249     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11252     doc.ClearSelection2 True
11253     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11254     Remember "4", feature
End Sub

Private Sub Build106()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11263     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11266     doc.ClearSelection2 True
11267     StartSketch "XZ", Nothing, 0.0#
11268     p = LocalPoint(0.0#, 0.0#, 0.0#)
11269     q = LocalPoint(0.04#, 0.0#, 0.0#)
11270     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11271     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11273     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11274     EndEntity
11275     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11277     segment.ConstructionGeometry = False
11278     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11279     p = LocalPoint(0.04#, 0.0#, 0.0#)
11280     q = LocalPoint(0.04#, 0.0#, 0.005#)
11281     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11282     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11284     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11285     EndEntity
11286     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11288     segment.ConstructionGeometry = False
11289     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11290     p = LocalPoint(0.04#, 0.0#, 0.005#)
11291     q = LocalPoint(0.005#, 0.0#, 0.005#)
11292     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11293     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11295     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11296     EndEntity
11297     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11299     segment.ConstructionGeometry = False
11300     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11301     p = LocalPoint(0.005#, 0.0#, 0.005#)
11302     q = LocalPoint(0.005#, 0.0#, 0.03#)
11303     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11304     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11306     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11307     EndEntity
11308     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11310     segment.ConstructionGeometry = False
11311     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11312     p = LocalPoint(0.005#, 0.0#, 0.03#)
11313     q = LocalPoint(0.0#, 0.0#, 0.03#)
11314     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11315     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11317     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11318     EndEntity
11319     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11321     segment.ConstructionGeometry = False
11322     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11323     p = LocalPoint(0.0#, 0.0#, 0.03#)
11324     q = LocalPoint(0.0#, 0.0#, 0.0#)
11325     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11326     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11328     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11329     EndEntity
11330     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11332     segment.ConstructionGeometry = False
11333     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11335     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11337     doc.SketchManager.InsertSketch True
11338     Set feature = NewestFeature()
11339     Remember "0", feature
11340     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11343     doc.ClearSelection2 True
11344     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11346     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11348     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11349     Remember "1", feature
11350     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11353     doc.ClearSelection2 True
11354     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11355     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11357     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11358     Remember "2", feature
End Sub

Private Sub Build107()
    Dim feature As Object
11363     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11366     doc.ClearSelection2 True
11367     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11368     Set feature = doc
11369     Remember "0", feature
End Sub
