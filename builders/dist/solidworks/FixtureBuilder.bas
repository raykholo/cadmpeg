Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.23.6 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.23.6"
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
256     For i = 0 To 107 - 1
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
657     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
659         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
661     If found = 0 Then
662         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
663         Exit Sub
    End If
665     Do
666         changed = False
667         For i = 0 To 107 - 1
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
2351     Set feature = FindFeature("SheetMetal")
2352     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2354     Set sheetData = feature.GetDefinition()
2355     Require sheetData, "Sheet-Metal feature data unavailable"
2356     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2361             Set allowance = sheetData.GetCustomBendAllowance()
2362             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2364             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2366             measured = allowance.KFactor
    End Select
2368     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2369     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2373     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2374     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2380     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2382         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2383         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2385         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2387         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2390     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2392     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2393     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2403     baseRoute = ""
2404     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2405     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2406     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2408     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2409     If Not feature Is Nothing Then
2410         baseRoute = "insert"
2411         Set BaseFlangeFeature = feature
2412         Exit Function
    End If
2414     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2418     RecordMitigation "baseflange-doc-example", True, True
2419     PrepareBaseFlange profileFeature, kFactor, False
2420     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2422     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2423     If Not feature Is Nothing Then
2424         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2426         Set sheet = FindFeature("SheetMetal")
2427         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2429         Set sheetData = sheet.GetDefinition()
2430         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2432         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2434         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2436         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2438         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2440         sheetData.ReleaseSelectionAccess
2441         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2442         baseRoute = "insert"
2443         Set BaseFlangeFeature = feature
2444         Exit Function
    End If
2446     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2448     RecordMitigation "baseflange-featuredata", True, True
2449     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2450     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2452     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2453     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2455     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2457     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2460     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2462         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2464         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2467         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2470     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2472     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2474     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2476     Set feature = doc.FeatureManager.CreateFeature(baseData)
2477     If Not feature Is Nothing Then
2478         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2479         baseRoute = "featuredata"
2480         Set BaseFlangeFeature = feature
2481         Exit Function
    End If
2483     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2484     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2490     Set flange = FindFeature("SMBaseFlange")
2491     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2493     Set baseFlangeData = flange.GetDefinition()
2494     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2496     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2497     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2499         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2501         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2504         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2506         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2509     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2511     baseFlangeData.ReleaseSelectionAccess
2512     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2513     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2518     near = MeasuredExtreme(axisIndex, -side)
2519     far = MeasuredExtreme(axisIndex, side)
2520     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2521         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2523         BaseFlangeSide = "wrong"
    Else
2525         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2530     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2535     doc.EditUndo2 1
2536     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2545     Set profileFeature = lastFeature
2546     Require profileFeature, "Base flange profileFeature sketch missing"
2547     origin = planeOffset * 1000#
2548     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2550     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2551     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2552     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2553     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2555         RecordMitigation "baseflange-thicken-reverse", True, True
2556         BaseFlangeUndo
2557         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2558         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2559         If verdict = "ok" Then
2560             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2562             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2565             RecordMitigation "baseflange-reverse-direction", True, True
2566             BaseFlangeUndo
2567             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2568             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2569             If verdict = "ok" Then
2570                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2572                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2575                 RecordMitigation "baseflange-modify-reverse", True, True
2576                 BaseFlangeUndo
2577                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2578                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2579                 For Each member In Array("ReverseThickness", "ReverseDirection")
2580                     If verdict = "ok" Then Exit For
2581                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2582                     FlipBuiltBaseFlange CStr(member), tried
2583                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2584                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2585                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2586                         FlipBuiltBaseFlange CStr(member), tried
2587                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2590                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2591                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2595     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2596     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2605     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2607     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2608     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2610     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2612     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2614     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2616     Set profileSketch = doc.SketchManager.ActiveSketch
2617     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2619     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2620     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2621     If IsArray(spanStart) Then
2622         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2623         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2624         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2628         doc.ClearSelection2 True
2629         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2631         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2633         segments = profileSketch.GetSketchSegments()
2634         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2635         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2637         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2639         Set endPoint = profileLine.GetEndPoint2()
2640         Require startPoint, "Converted flange edge has no start point"
2641         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2643         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2645         pb = Array(endPoint.X, endPoint.Y, 0#)
2646         count = 4
    End If
2648     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2649     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2650     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2651     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2652     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2653     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2654     For i = 0 To count - 2
2655         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2656         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2658         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2659         EndEntity
2660         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2663     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2665     doc.SketchManager.InsertSketch True
2666     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2670     Set flangeEdges(0) = edge
2671     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2672     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2680     ReDim edges(count - 1)
2681     ReDim sketches(count - 1)
2682     For i = 0 To count - 1
2683         Set edges(i) = flangeEdges(i)
2684         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2687     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2688     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2689     edgeList = edges
2690     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2692     result = flangeData.AddEdges(edgeList, sketchList)
2693     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2695     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2697     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2699     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2701     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2703     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2705     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2707     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2709     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2711     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2713     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2714     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2716         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2718         flangeData.UseReliefRatio = (reliefMode = 1)
2719         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2721             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2724             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2726             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2730     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2731     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2733     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2734     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2736     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2737     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2738         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2740     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2746     If reliefType = swCornerCircularRelief Then
2747         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2749         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2751         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2753         kept = cornerItem.SlotLength
    Else
2755         Exit Sub
    End If
2757     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2764     lengthMode = probeCandidate
2765     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2766     MultiEdgeLength = height
2767     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2768     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2769     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2779     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2781     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2783     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2784     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2786     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2788     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2789     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2793         RecordMitigation "corner-relief-body-scope", True, True
2794         bodyList = SolidBodies()
2795         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2796         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2798         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2800         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2801         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2802         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2803         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2805         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2806         If reliefError = swCornerReliefError_InvalidBody Then
2807             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2809             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2810             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2812             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2814         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2816     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2817     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2818     For index = LBound(corners) To UBound(corners)
2819         Set cornerItem = corners(index)
2820         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2822             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2824             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2826             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2831     For index = LBound(corners) To UBound(corners)
2832         Set cornerItem = corners(index)
2833         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2836     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2837     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2838     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2848     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2850     b = edge.GetEndVertex().GetPoint()
2851     length = PointDistance(a, b)
2852     If kind = "width" Then
2853         If PointDistance(corner, b) < 0.000000001 Then
2854             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2856             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2858         startAt = firstValue: endAt = firstValue + secondValue
    Else
2860         k = 0
2861         For i = 1 To 2
2862             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2864         If b(k) < a(k) Then
2865             swap = a: a = b: b = swap
        End If
2867         startAt = firstValue: endAt = length - secondValue
    End If
2869     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2870     For i = 0 To 2
2871         unit(i) = (b(i) - a(i)) / length
2872         startPoint(i) = a(i) + unit(i) * startAt
2873         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2875     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2882     first = LBound(matrix)
2883     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2884     length = Sqr(du * du + dv * dv)
2885     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2886     nu = -dv / length: nv = du / length
2887     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2888     If component * side < 0 Then
2889         nu = -nu: nv = -nv: component = -component
    End If
2891     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2892     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2903     candidate = probeCandidate
2904     If Len(candidate) = 0 Then candidate = "reverse-false"
2905     reverseSide = (Right$(candidate, 12) = "reverse-true")
2906     before = MeasuredExtreme(hemAxis, 1)
2907     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2908     target(0) = x: target(1) = y: target(2) = z
2909     If Left$(candidate, 15) = "edge-other-face" Then
2910         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2913     doc.ClearSelection2 True
2914     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2915     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2917     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2918     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2920     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2921     after = MeasuredExtreme(hemAxis, 1)
2922     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2923     added = volumeAfter - volumeBefore
2924     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2925     If added < 0.001 Then
2926         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2927         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2929     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2930     middle = before - thickness * 1000# / 2#
2931     delta = centroid - middle
2932     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2933     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2934     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2935     probeNote = noteText
2936     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2941     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2942     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2943         RecordMitigation "hem-edge-at-flange-top", False, True
2944         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2949     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2959     matrix = view.ModelToViewTransform.ArrayData
2960     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2961     first = LBound(matrix)
2962     For i = 0 To 5
2963         ones = 0
2964         zeros = 0
2965         For j = 0 To 2
2966             If i < 3 Then
2967                 value = CDbl(matrix(first + 3 * i + j))
            Else
2969                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2971             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2972             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2974         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2976     For i = 0 To 2
2977         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2984     first = LBound(matrix)
2985     For j = 0 To 2
2986         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2988     For i = 0 To 2
2989         For j = 0 To 2
2990             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2993     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2997     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3005     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3010     For i = 0 To 2
3011         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3013     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3019     stored = record(key)
3020     If convert = 0 Then
3021         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3023         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
3034     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
3036     matrix = view.ModelToViewTransform.ArrayData
3037     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
3039     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3040     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3041     Set found = New Collection
3042     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3044         Set curve = entity.GetCurve()
3045         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3047             If curve.IsLine() Then
3048                 Set record = CreateObject("Scripting.Dictionary")
3049                 record("kind") = "line"
3050                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3052                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3054                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3056                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3059                 parameters = curve.CircleParams
3060                 Set record = CreateObject("Scripting.Dictionary")
3061                 record("kind") = "circle"
3062                 Set record("entity") = entity
3063                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3065                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3070     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3071     chosen = -1
3072     For convert = 0 To 1
3073         ok = True
3074         For Each record In found
3075             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3076             If record("kind") = "line" Then
3077                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3080         If ok Then
3081             chosen = convert
3082             Exit For
        End If
    Next convert
3085     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3086     spaceName = IIf(chosen = 0, "model", "view")
3087     For Each record In found
3088         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3089         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3091     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3097     For Each record In records
3098         If record("kind") = "line" Then
3099             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3100                 Set PlanSingle = record
3101                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3110     For Each record In records
3111         If record("kind") = "circle" Then
3112             If NearFlat(record("a"), point) Then
3113                 Set PlanReference = record
3114                 Exit Function
            End If
        End If
    Next record
3118     For Each record In records
3119         If record("kind") = "line" Then
3120             a = record("a")
3121             b = record("b")
3122             runX = b(0) - a(0)
3123             runY = b(1) - a(1)
3124             size = Sqr(runX * runX + runY * runY)
3125             If size > 0.000000001 Then
3126                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3127                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3128                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3129                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3130                         Set PlanReference = record
3131                         Exit Function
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
3143     dx = second(0) - first(0)
3144     dy = second(1) - first(1)
3145     length = Sqr(dx * dx + dy * dy)
3146     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3147     Set lineRecord = PlanSingle(records, first, second)
3148     If Not lineRecord Is Nothing Then
3149         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3151         DimensionPlan.Add lineRecord
3152         Exit Function
    End If
3154     Set one = PlanReference(records, first, dx / length, dy / length)
3155     Set two = PlanReference(records, second, dx / length, dy / length)
3156     If one Is Nothing Or two Is Nothing Then Exit Function
3157     If one Is two Then Exit Function
3158     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3160     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3162     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3166     On Error GoTo Failed
3167     Pick entity, appendSelection, 0
3168     TryPick = True
3169     Exit Function
Failed:
3171     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3178     doc.ClearSelection2 True
3179     If source Is Nothing Then
3180         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3182         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3185         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3187         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3189         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3191     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3195     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3196         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3198         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3200         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3202         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3203         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3205     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3211     For Each record In plan
3212         If Len(kinds) > 0 Then kinds = kinds & "+"
3213         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3216     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3218     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3220     doc.ClearSelection2 True
3221     Set pickView = view
3222     i = 0
3223     For Each record In plan
3224         If Not TryPick(record("entity"), i > 0) Then
3225             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3227             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3228             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3230         i = i + 1
    Next record
3232     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3234     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3236     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3238     Set display = doc.AddDimension2(textX, textY, 0#)
3239     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3241     Set dimensionValue = display.GetDimension2(0)
3242     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3244     measured = dimensionValue.SystemValue / 0.001
3245     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3247     doc.ClearSelection2 True
3248     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3254     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3256     Set view = drawingInterface.GetFirstView()
3257     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3259         Set display = view.GetFirstDisplayDimension5()
3260         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3262             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3263             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3265             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3267             If seen.Exists(key) Then
3268                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3271                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3274             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3277         Set view = view.GetNextView()
    Loop
3279     For i = LBound(expected) To UBound(expected)
3280         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3282         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3283         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3285             seen.Remove key
        Else
3287             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3291     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3292     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3303     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3305     Set sheetObject = drawingInterface.GetCurrentSheet()
3306     Require sheetObject, "The new drawing has no current sheet"
3307     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3309     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3310     labels = Array("base", "vertical", "beside")
3311     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3312     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3313     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3314     For k = 0 To 2
3315         Set activeView = views(k)
3316         axes(k) = ViewDrop(activeView)
3317         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3319         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3321     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3322     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3323     ReDim expected(UBound(dims))
3324     For index = 0 To UBound(dims)
3325         dimensionItem = dims(index)
3326         expected(index) = CDbl(dimensionItem(0))
3327         chosenView = -1
3328         For k = 0 To 2
3329             If Not cacheDone(k) Then
3330                 Set activeView = views(k)
3331                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3332                 cacheDone(k) = True
            End If
3334             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3335             If Not plan Is Nothing Then
3336                 chosenView = k
3337                 Exit For
            End If
        Next k
3340         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3341         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3343         outline = activeView.GetOutline()
3344         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3345         text = ""
    stepLabel = currentIdentity & ": Count"
3347         For k = 0 To plan.Count - 1
3348             If k > 0 Then text = text & " + "
3349             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3352         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3354     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3361     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3363     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3364     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3366     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3367     If Err.Number = 0 Then SaveFile path
3368     failureNumber = Err.Number
3369     failure = Err.Description
3370     failingStep = stepLabel
3371     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3373     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3374     stepLabel = failingStep
3375     On Error GoTo 0
3376     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3377     stepLabel = currentIdentity & ": DXF file check"
3378     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3380     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3382     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3384     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3389     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3390     Set BreakCornerFeature = NewestFeature()
3391     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3393     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3399     Set FoldedFlatPattern = FindFeature("FlatPattern")
3400     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3402     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3403     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3404     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3416     along = distance: across = distance * Tan(angle)
3417     If wantFlipped Then
3418         wanted = across: other = along
    Else
3420         wanted = along: other = across
    End If
3422     flipBit = wantFlipped
3423     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3425         doc.ClearSelection2 True
3426         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3427         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3429         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3430         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3431         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3433         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3434         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3435         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3436         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3437         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3439         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3441         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3443         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3444         flipBit = Not flipBit
    Next attempt
3446     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3447     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3454     RecordMitigation "fillet3-variable-doc-example", True, True
3455     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3457     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3459         doc.ClearSelection2 True
3460         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3463     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3464     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3475     RecordMitigation "fillet-variable-featuredata", True, True
3476     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3477     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3478     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3480     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3482     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3483     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3485     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3486     Set edgeArray(0) = edge
3487     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3489     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3491     count = filletData.FilletItemsCount
3492     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3494         RecordMitigation "fillet-variable-access-selections", True, True
3495         firstCount = count
3496         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3497         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3499         accessed = filletData.AccessSelections(doc, Nothing)
3500         failureNumber = Err.Number
3501         failure = Err.Description
3502         Err.Clear
3503         On Error GoTo 0
3504         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3508             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3509             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3511         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3513         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3515         count = filletData.FilletItemsCount
3516         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3518             If accessed Then filletData.ReleaseSelectionAccess
3519             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3521         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3524     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3526     Set ends(1) = edge.GetEndVertex()
3527     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3529         Set filletItem = filletData.GetFilletItemAtIndex(index)
3530         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3531         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3533         point = filletItem.GetPoint()
3534         failure = Err.Description
3535         If Err.Number <> 0 Then point = Empty
3536         Err.Clear
3537         On Error GoTo 0
3538         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3539         matched = -1
3540         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3542             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3544         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3545         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3546         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3548         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3551     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3553     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3554     If VariableFilletFeatureData Is Nothing Then
3555         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3557         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3563     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3568     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3569     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3575     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3577     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3578     If Err.Number <> 0 Then
3579         Err.Clear
3580         SelectionDetail = "sel=?"
3581         Exit Function
    End If
3583     For i = 1 To total
3584         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3586         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3595         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3597         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3599     Err.Clear
3600     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3606     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3608     point = vertex.GetPoint()
3609     If Err.Number <> 0 Or Not IsArray(point) Then
3610         Err.Clear
3611         VertexText = "?"
3612         Exit Function
    End If
3614     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3620     ItemKind = "?"
3621     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3623     found = target.GetPoint()
3624     If Err.Number = 0 Then
3625         ItemKind = "V"
3626         Exit Function
    End If
3628     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3630     Set found = target.GetCurve()
3631     If Err.Number = 0 Then ItemKind = "E"
3632     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3638     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3640     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3641     If Err.Number <> 0 Or filletData Is Nothing Then
3642         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3643         Err.Clear
3644         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3647     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3649     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3651     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3653     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3654     Set edgeArray(0) = edge
3655     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3657     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3659     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3661     Set item = filletData.GetFilletItemAtIndex(0)
3662     If item Is Nothing Then
3663         text = text & " item0=none"
    Else
3665         text = text & " item0=" & ItemKind(item)
    End If
3667     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3668     Err.Clear
3669     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
3674     If Len(steps) > 0 Then steps = steps & " "
3675     If Err.Number <> 0 Then
3676         steps = steps & label & "=ERR"
    Else
3678         steps = steps & label & "=ok"
    End If
3680     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
3689     On Error Resume Next
3690     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3692     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
3693     If Err.Number <> 0 Or varFilletData Is Nothing Then
3694         NoteAdd "def=none " & Left$(Err.Description, 40)
3695         Err.Clear
3696         Exit Function
    End If
3698     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
3700     count = varFilletData.FilletEdgeCount
3701     steps = "ne=" & CStr(count)
3702     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
3704     varFilletData.DefaultRadius = startRadius
3705     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
3707     varFilletData.SetRadius vertex0, startRadius
3708     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
3710     varFilletData.SetRadius vertex1, endRadius
3711     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
3713     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
3715     radius1 = varFilletData.GetRadius(vertex1) * 1000#
3716     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
3717     Err.Clear
3718     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3720     Set created = doc.FeatureManager.CreateFeature(varFilletData)
3721     If Err.Number <> 0 Then
3722         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
3723         Err.Clear
3724         Exit Function
    End If
3726     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
3732     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3734     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3736     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3738     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
3739     If Err.Number <> 0 Then
3740         FilletControlPoint = "ERR"
    Else
3742         FilletControlPoint = YesNo(picked)
    End If
3744     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
3754     chosen = probeCandidate
3755     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3756     middle = (startRadius + endRadius) / 2#
3757     options = 1 Or 4 Or 64 Or 128
3758     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3759     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3761     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3763     Set vertices(1) = edge.GetEndVertex()
3764     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3765     beforeName = NewestName()
3766     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
3768     doc.ClearSelection2 True
3769     Pick edge, False, 1
3770     If chosen = "createfeature-varfillet-data" Then
3771         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
3773         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
3774         NoteAdd "before call " & SelectionDetail()
3775         pairZero(0) = 0#: pairZero(1) = 0#
3776         zeroPair = pairZero
3777         oneZero(0) = 0#
3778         zeroOne = oneZero
3779         onePoint(0) = middle
3780         pointRadius = onePoint
3781         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
3784                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
3787                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
3790                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
3792                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
3795     If Not feature Is Nothing Then returnText = "feature"
3796     NoteAdd "ret=" & returnText
3797     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3799         Set newest = NewestFeature()
3800         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3802             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3804                 NoteAdd "newest=" & newest.Name
3805                 Set feature = newest
            End If
        End If
    End If
3809     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3813     If value Then
3814         YesNo = "True"
    Else
3816         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3825     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3827     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3829     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3830     If selected Or after = before + 1 Then
3831         If Not selected Then
3832             RecordMitigation "feature-select2-false-but-selected", True, True
3833             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3835         Exit Sub
    End If
3837     If Len(byNameType) > 0 Then
3838         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3840         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3842         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3843             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3844             Exit Sub
        End If
    End If
3847     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3853     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3854     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3856         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3858         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3860         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3861         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3862         If grew = 1 Then
3863             If i > 0 Then
3864                 RecordMitigation "start-point-select-type", True, True
3865                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3867             SelectStartPoint = CStr(kinds(i))
3868             Exit Function
        End If
    Next i
3871     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3877     If candidate Is Nothing Then
3878         Set made = NewestFeature()
    Else
3880         Set made = candidate
    End If
3882     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3884     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3886     shown = made.Name
3887     For Each piece In Split(LCase$(wanted), "|")
3888         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3890     If shown = beforeName Or Not found Then
3891         stepLabel = currentIdentity & ": " & apiName
3892         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3894     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3899     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3901     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3905     If returned Then Exit Sub
3906     RecordMitigation "variable-helix-call-returned-false", False, True
3907     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3915     Set helixData = helix.GetDefinition()
3916     If helixData Is Nothing Then
3917         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3918         Exit Sub
    End If
3920     pitchCount = "n/a"
3921     If wantVariable Then
3922         pitchCount = "unreadable"
3923         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3925         pitchCount = CStr(helixData.PitchCount)
3926         If Err.Number <> 0 Then pitchCount = "unreadable"
3927         Err.Clear
3928         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3931     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3933     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3938     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3939     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3941         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3943     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3945         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3947     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3949         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3951     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3952     If wantVariable And IsNumeric(pitchCount) Then
3953         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3955     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3962     doc.ClearSelection2 True
3963     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3964     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3966     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3967     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3968     HelixReadBack made, expected, label, False, 0
3969     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
3978     chosen = probeCandidate
3979     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
3980     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
3982     doc.ClearSelection2 True
3983     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3985         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3987         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
3989         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3991     beforeName = NewestName()
3992     probeNote = ""
3993     NoteAdd chosen & ": Helixdef " & CStr(defined)
3994     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
3995     If Len(returns) > 0 Then returns = returns & " "
3996     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
3997     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
3999         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
4001         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
4003     For i = 1 To (UBound(regions) + 1) \ 3 - 1
4004         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
4005         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
4007     NoteAdd returns
4008     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
4009     editing = "?"
4010     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4012     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
4013     Err.Clear
4014     On Error GoTo 0
4015     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
4017     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
4018     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
4019     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
4020     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
4021     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
4026     If failed Then
4027         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
4029         HelixReturnText = "-"
    ElseIf CBool(returned) Then
4031         HelixReturnText = "T"
    Else
4033         HelixReturnText = "F"
4034         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
4040     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
4042     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
4043     failed = (Err.Number <> 0)
4044     Err.Clear
4045     On Error GoTo 0
4046     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4051     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4053     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4054     failed = (Err.Number <> 0)
4055     Err.Clear
4056     On Error GoTo 0
4057     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4062     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4064     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4065     failed = (Err.Number <> 0)
4066     Err.Clear
4067     On Error GoTo 0
4068     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4073     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4075     returned = doc.ForceRebuild3(True)
4076     failed = (Err.Number <> 0)
4077     Err.Clear
4078     On Error GoTo 0
4079     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4084     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4093     Set reference = curveFeature.GetSpecificFeature2()
4094     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4096     Set firstEdge = reference.GetFirstSegment()
4097     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4099     Set curveObject = firstEdge.GetCurve()
4100     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4102     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4104     values = curveObject.Evaluate2(startParameter, 1)
4105     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4106     first = LBound(values)
4107     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4108     For i = 0 To 2
4109         helixStart(i) = CDbl(values(first + i))
4110         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4112     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4113     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4114     For i = 0 To 2
4115         helixTangent(i) = helixTangent(i) / length
    Next i
4117     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4124     Set reference = curveFeature.GetSpecificFeature2()
4125     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4127     Set edge = reference.GetFirstSegment()
4128     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4129     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4131         count = reference.GetSegmentCount()
4132         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4134             Set edge = reference.GetNextSegment()
4135             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4138     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4145     helixEndKnown = False
4146     On Error GoTo Unavailable
4147     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4149     Set curveObject = lastEdge.GetCurve()
4150     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4152     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4154     values = curveObject.Evaluate2(endParameter, 1)
4155     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4156     first = LBound(values)
4157     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4158     For i = 0 To 2
4159         helixEnd(i) = CDbl(values(first + i))
4160         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4162     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4163     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4164     For i = 0 To 2
4165         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4167     helixEndKnown = True
4168     Exit Sub
Unavailable:
4170     helixEndKnown = False
4171     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4178     Set edge = CurveEdge(curveFeature, wantEnd)
4179     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4181         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4184         Set vertex = edge.GetStartVertex()
    End If
4186     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4188     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4190     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4192     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4194     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4196     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4197     If wantEnd Then
4198         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4200         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4208     If PlaneHas("path-by-name") Then
4209         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4211         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4214     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4215     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4217         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4219         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4220         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4223         Set reference = curveFeature.GetSpecificFeature2()
4224         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4226         count = reference.GetSegmentCount()
4227         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4229         Set edge = reference.GetFirstSegment()
4230         For i = 1 To count
4231             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4233             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4235             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4237             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4239             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4242         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4243         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4245         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4254     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4256         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4258     SelectSweepPath curveFeature
4259     If PlaneHas("circular-profile") Then
4260         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4262         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4265         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4266         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4268         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4270         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4272         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4274         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4276         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4278         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4281         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4283     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4284         DiagEndFaces
4285         NoteProbe
    End If
4287     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4293     baseName = itemName
4294     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4295     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4300     PlaneBase = ""
4301     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4302     PlaneBase = probeCandidate
4303     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4308     PlaneHas = False
4309     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4314     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4319     For i = LBound(values) To UBound(values)
4320         If i > LBound(values) Then text = text & ","
4321         text = text & NoteNumber(CDbl(values(i)))
    Next i
4323     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4329     first = LBound(matrix)
4330     scaleFactor = CDbl(matrix(first + 12))
4331     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4332     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4333     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4334     For i = 0 To 2
4335         For j = 0 To 2
4336             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4339     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4343     diagLengthKnown = False
4344     diagLength = 0#
4345     diagEdges = 0
4346     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4347     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4355     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4356     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4357     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4358     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4359     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4360     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4361     text = text & " pierce=" & diagPierceText
4362     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4369     diagLengthKnown = False
4370     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4372     Set reference = curveFeature.GetSpecificFeature2()
4373     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4375     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4377     Set edge = reference.GetFirstSegment()
4378     For i = 1 To edgeCount
4379         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4381         Set curve = edge.GetCurve()
4382         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4384         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4386         total = total + curve.GetLength3(lowParameter, highParameter)
4387         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4389         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4391     diagLength = total * 1000#
4392     diagEdges = edgeCount
4393     diagLengthKnown = True
4394     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4396     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4403     diagCentreText = ""
4404     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4406     Set centrePoint = circleSegment.GetCenterPoint2()
4407     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4409     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4411     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4413     sz = centrePoint.Z
4414     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4416     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4417     If Err.Number <> 0 Then GoTo Finish
4418     If Not MatrixUsable(matrix) Then GoTo Finish
4419     model = MatrixInversePoint(matrix, sx, sy, sz)
4420     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4421     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4423     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4429     diagFacesText = ""
4430     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4432     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4433     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4434     For i = LBound(bodies) To UBound(bodies)
4435         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4437         faces = body.GetFaces()
4438         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4439         For j = LBound(faces) To UBound(faces)
4440             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4442             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4444                 box = face.GetBox()
4445                 If Err.Number = 0 And IsArray(box) Then
4446                     first = LBound(box)
4447                     count = count + 1
4448                     If count <= 3 Then
4449                         If Len(text) > 0 Then text = text & ";"
4450                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4453                 Err.Clear
            End If
4455             Err.Clear
        Next j
    Next i
4458     diagFacesText = text
4459     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4461     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4466     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4473     doc.SketchManager.Insert3DSketch True
4474     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4475     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4477     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4478     EndEntity
4479     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4481     doc.SketchManager.Insert3DSketch True
4482     Set sketchFeature = NewestFeature()
4483     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4485     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4487     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4489     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4491     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4499     DiagReset
4500     CurveStart curveFeature
4501     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4502     note = ""
4503     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4504     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4506     CurveEnd curveFeature
4507     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4508     DiagCurveLength curveFeature
4509     chosen = PlaneBase()
4510     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4512     doc.ClearSelection2 True
4513     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4514     first = swRefPlaneReferenceConstraint_Perpendicular
4515     second = swRefPlaneReferenceConstraint_Coincident
4516     If chosen = "origin-on-curve" Then
4517         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4518         second = 0
4519         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4521         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4523         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4525         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4527     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4528     NoteProbe
4529     summary = SelectionSummary()
4530     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4532     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4533     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4534     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4539     If helixStartKnown Then
4540         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4542         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4550     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4552     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4553     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4554     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4555     first = LBound(matrix)
4556     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4557     If dotValue > 1# Then dotValue = 1#
4558     If dotValue < 0.000000000001 Then
4559         angle = 1.5707963267949
    Else
4561         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4563     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4565     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4566     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4567     NoteProbe
4568     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4571         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4572         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4573         If dotValue > 1# Then dotValue = 1#
4574         If dotValue < 0.000000000001 Then
4575             farAngle = 1.5707963267949
        Else
4577             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4579         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4581         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4582             RecordMitigation "profile-plane-through-curve-end", True, True
4583             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4584             For i = 0 To 2
4585                 helixStart(i) = helixEnd(i)
4586                 helixTangent(i) = helixEndTangent(i)
            Next i
4588             localValues = farValues
4589             angle = farAngle
4590             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4593     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4594     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4600     doc.ClearSelection2 True
4601     sketchPlane = "on_plane"
4602     Require planeFeature, "Profile plane was not built"
4603     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4605     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4607     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4612     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4613     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4614     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4621     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4623         diagPierceText = "off"
4624         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4625         Exit Sub
    End If
4627     diagPierceText = "on"
4628     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4630     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4632     Set centrePoint = circleSegment.GetCenterPoint2()
4633     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4635     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4637     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4639     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4641     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4643     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4644     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4646     doc.SketchAddConstraints "sgATPIERCE"
4647     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4648     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4650     doc.ClearSelection2 True
4651     Exit Sub
Skipped:
4653     reason = Err.Description
4654     On Error Resume Next
4655     RecordMitigation "pierce-relation-skipped", True, True
4656     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4657     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4659     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4663     Select Case index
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
4775     Select Case index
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
4887     Select Case index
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
4899     Select Case index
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
5011     checkFailures = ""
5012     checkReport = ""
5013     Select Case index
        Case 0
5015             ExpectVolume 6000.0#
5016             ExpectBound 0, -1, -10.0#
5017             ExpectBound 1, -1, -15.0#
5018             ExpectBound 2, -1, 0.0#
5019             ExpectBound 0, 1, 10.0#
5020             ExpectBound 1, 1, 15.0#
5021             ExpectBound 2, 1, 10.0#
        Case 1
5023             ExpectVolume 7200.0#
5024             ExpectBound 0, -1, -10.0#
5025             ExpectBound 1, -1, -15.0#
5026             ExpectBound 2, -1, 0.0#
5027             ExpectBound 0, 1, 10.0#
5028             ExpectBound 1, 1, 15.0#
5029             ExpectBound 2, 1, 12.0#
        Case 2
5031             ExpectVolume 62831.85#
5032             ExpectBound 0, -1, -30.0#
5033             ExpectBound 1, -1, -30.0#
5034             ExpectBound 2, -1, 0.0#
5035             ExpectBound 0, 1, 30.0#
5036             ExpectBound 1, 1, 30.0#
5037             ExpectBound 2, 1, 40.0#
        Case 3
5039             ExpectVolume 47123.89#
5040             ExpectBound 2, -1, 0.0#
5041             ExpectBound 2, 1, 40.0#
        Case 4
5043             ExpectVolume 5803.65#
5044             ExpectBound 0, -1, -10.0#
5045             ExpectBound 1, -1, -15.0#
5046             ExpectBound 2, -1, 0.0#
5047             ExpectBound 0, 1, 10.0#
5048             ExpectBound 1, 1, 15.0#
5049             ExpectBound 2, 1, 10.0#
        Case 5
5051             ExpectVolume 5671.7#
5052             ExpectBound 0, -1, -10.0#
5053             ExpectBound 1, -1, -15.0#
5054             ExpectBound 2, -1, 0.0#
5055             ExpectBound 0, 1, 10.0#
5056             ExpectBound 1, 1, 15.0#
5057             ExpectBound 2, 1, 10.0#
        Case 6
5059             ExpectVolume 5991.42#
5060             ExpectBound 0, -1, -10.0#
5061             ExpectBound 1, -1, -15.0#
5062             ExpectBound 2, -1, 0.0#
5063             ExpectBound 0, 1, 10.0#
5064             ExpectBound 1, 1, 15.0#
5065             ExpectBound 2, 1, 10.0#
        Case 7
5067             ExpectVolume 5980.69#
5068             ExpectBound 0, -1, -10.0#
5069             ExpectBound 1, -1, -15.0#
5070             ExpectBound 2, -1, 0.0#
5071             ExpectBound 0, 1, 10.0#
5072             ExpectBound 1, 1, 15.0#
5073             ExpectBound 2, 1, 10.0#
        Case 8
5075             ExpectVolume 5982.83#
5076             ExpectBound 0, -1, -10.0#
5077             ExpectBound 1, -1, -15.0#
5078             ExpectBound 2, -1, 0.0#
5079             ExpectBound 0, 1, 10.0#
5080             ExpectBound 1, 1, 15.0#
5081             ExpectBound 2, 1, 10.0#
        Case 9
5083             ExpectBound 0, -1, -10.0#
5084             ExpectBound 1, -1, -15.0#
5085             ExpectBound 2, -1, 0.0#
5086             ExpectBound 0, 1, 10.0#
5087             ExpectBound 1, 1, 15.0#
5088             ExpectBound 2, 1, 10.0#
        Case 10
5090             ExpectBound 0, -1, -10.0#
5091             ExpectBound 1, -1, -15.0#
5092             ExpectBound 2, -1, 0.0#
5093             ExpectBound 0, 1, 10.0#
5094             ExpectBound 1, 1, 15.0#
5095             ExpectBound 2, 1, 10.0#
        Case 11
5097             ExpectVolume 5990.0#
5098             ExpectBound 0, -1, -10.0#
5099             ExpectBound 1, -1, -15.0#
5100             ExpectBound 2, -1, 0.0#
5101             ExpectBound 0, 1, 10.0#
5102             ExpectBound 1, 1, 15.0#
5103             ExpectBound 2, 1, 10.0#
        Case 12
5105             ExpectVolume 5977.5#
5106             ExpectBound 0, -1, -10.0#
5107             ExpectBound 1, -1, -15.0#
5108             ExpectBound 2, -1, 0.0#
5109             ExpectBound 0, 1, 10.0#
5110             ExpectBound 1, 1, 15.0#
5111             ExpectBound 2, 1, 10.0#
        Case 13
5113             ExpectVolume 5980.0#
5114             ExpectBound 0, -1, -10.0#
5115             ExpectBound 1, -1, -15.0#
5116             ExpectBound 2, -1, 0.0#
5117             ExpectBound 0, 1, 10.0#
5118             ExpectBound 1, 1, 15.0#
5119             ExpectBound 2, 1, 10.0#
        Case 14
5121             ExpectVolume 5980.0#
5122             ExpectBound 0, -1, -10.0#
5123             ExpectBound 1, -1, -15.0#
5124             ExpectBound 2, -1, 0.0#
5125             ExpectBound 0, 1, 10.0#
5126             ExpectBound 1, 1, 15.0#
5127             ExpectBound 2, 1, 10.0#
        Case 15
5129             ExpectVolume 5976.91#
5130             ExpectBound 0, -1, -10.0#
5131             ExpectBound 1, -1, -15.0#
5132             ExpectBound 2, -1, 0.0#
5133             ExpectBound 0, 1, 10.0#
5134             ExpectBound 1, 1, 15.0#
5135             ExpectBound 2, 1, 10.0#
        Case 16
5137             ExpectVolume 5976.91#
5138             ExpectBound 0, -1, -10.0#
5139             ExpectBound 1, -1, -15.0#
5140             ExpectBound 2, -1, 0.0#
5141             ExpectBound 0, 1, 10.0#
5142             ExpectBound 1, 1, 15.0#
5143             ExpectBound 2, 1, 10.0#
        Case 17
5145             ExpectVolume 2098.5#
5146             ExpectBound 0, -1, -10.0#
5147             ExpectBound 1, -1, -15.0#
5148             ExpectBound 2, -1, 0.0#
5149             ExpectBound 0, 1, 10.0#
5150             ExpectBound 1, 1, 15.0#
5151             ExpectBound 2, 1, 10.0#
        Case 18
5153             ExpectVolume 2672.0#
5154             ExpectBound 0, -1, -10.0#
5155             ExpectBound 1, -1, -15.0#
5156             ExpectBound 2, -1, 0.0#
5157             ExpectBound 0, 1, 10.0#
5158             ExpectBound 1, 1, 15.0#
5159             ExpectBound 2, 1, 10.0#
        Case 19
5161             ExpectVolume 11623.01#
5162             ExpectBound 0, -1, 0.0#
5163             ExpectBound 1, -1, 0.0#
5164             ExpectBound 2, -1, 0.0#
5165             ExpectBound 0, 1, 60.0#
5166             ExpectBound 1, 1, 40.0#
5167             ExpectBound 2, 1, 5.0#
        Case 20
5169             ExpectVolume 11497.35#
5170             ExpectBound 0, -1, 0.0#
5171             ExpectBound 1, -1, 0.0#
5172             ExpectBound 2, -1, 0.0#
5173             ExpectBound 0, 1, 60.0#
5174             ExpectBound 1, 1, 40.0#
5175             ExpectBound 2, 1, 5.0#
        Case 21
5177             ExpectVolume 13288.94#
5178             ExpectBound 0, -1, -30.0#
5179             ExpectBound 1, -1, -30.0#
5180             ExpectBound 2, -1, 0.0#
5181             ExpectBound 0, 1, 30.0#
5182             ExpectBound 1, 1, 30.0#
5183             ExpectBound 2, 1, 5.0#
        Case 22
5185             ExpectVolume 13006.19#
5186             ExpectBound 0, -1, -30.0#
5187             ExpectBound 1, -1, -30.0#
5188             ExpectBound 2, -1, 0.0#
5189             ExpectBound 0, 1, 30.0#
5190             ExpectBound 1, 1, 30.0#
5191             ExpectBound 2, 1, 5.0#
        Case 23
5193             ExpectVolume 6250.0#
5194             ExpectBound 0, -1, -10.0#
5195             ExpectBound 1, -1, -20.0#
5196             ExpectBound 2, -1, 0.0#
5197             ExpectBound 0, 1, 10.0#
5198             ExpectBound 1, 1, 20.0#
5199             ExpectBound 2, 1, 10.0#
        Case 24
5201             ExpectVolume 6300.0#
5202             ExpectBound 0, -1, -10.0#
5203             ExpectBound 1, -1, -20.0#
5204             ExpectBound 2, -1, 0.0#
5205             ExpectBound 0, 1, 10.0#
5206             ExpectBound 1, 1, 20.0#
5207             ExpectBound 2, 1, 10.0#
        Case 25
5209             ExpectVolume 825.71#
        Case 26
5211             ExpectVolume 1290.17#
        Case 27
5213             ExpectBound 0, -1, -10.0#
5214             ExpectBound 1, -1, -10.0#
5215             ExpectBound 2, -1, 0.0#
5216             ExpectBound 0, 1, 10.0#
5217             ExpectBound 1, 1, 10.0#
5218             ExpectBound 2, 1, 30.0#
        Case 28
5220             ExpectBound 0, -1, -10.0#
5221             ExpectBound 1, -1, -10.0#
5222             ExpectBound 2, -1, 0.0#
5223             ExpectBound 0, 1, 10.0#
5224             ExpectBound 1, 1, 10.0#
5225             ExpectBound 2, 1, 40.0#
        Case 29
5227             ExpectVolume 6000.0#
5228             ExpectSize 0, 20.0#
5229             ExpectSize 1, 30.0#
5230             ExpectSize 2, 10.0#
        Case 30
5232             ExpectVolume 9375.0#
5233             ExpectSize 0, 25.0#
5234             ExpectSize 1, 30.0#
5235             ExpectSize 2, 12.5#
        Case 31
5237             ExpectVolume 392.7#
5238             ExpectBound 0, -1, -5.0#
5239             ExpectBound 1, -1, -5.0#
5240             ExpectBound 2, -1, 15.0#
5241             ExpectBound 0, 1, 5.0#
5242             ExpectBound 1, 1, 5.0#
5243             ExpectBound 2, 1, 20.0#
        Case 32
5245             ExpectVolume 392.7#
5246             ExpectBound 0, -1, -5.0#
5247             ExpectBound 1, -1, -5.0#
5248             ExpectBound 2, -1, 20.0#
5249             ExpectBound 0, 1, 5.0#
5250             ExpectBound 1, 1, 5.0#
5251             ExpectBound 2, 1, 25.0#
        Case 33
5253             ExpectVolume 299.43#
        Case 34
5255             ExpectVolume 318.09#
        Case 35
5257             ExpectVolume 6000.0#
5258             ExpectBound 0, -1, -10.0#
5259             ExpectBound 1, -1, -15.0#
5260             ExpectBound 2, -1, 0.0#
5261             ExpectBound 0, 1, 10.0#
5262             ExpectBound 1, 1, 15.0#
5263             ExpectBound 2, 1, 10.0#
        Case 36
5265             ExpectVolume 6000.0#
5266             ExpectBound 0, -1, -10.0#
5267             ExpectBound 1, -1, -15.0#
5268             ExpectBound 2, -1, 0.0#
5269             ExpectBound 0, 1, 10.0#
5270             ExpectBound 1, 1, 15.0#
5271             ExpectBound 2, 1, 10.0#
        Case 37
5273             ExpectVolume 392.7#
5274             ExpectSize 0, 5.0#
5275             ExpectSize 1, 5.0#
5276             ExpectSize 2, 20.0#
        Case 38
5278             ExpectVolume 12000.0#
5279             ExpectBound 0, -1, 0.0#
5280             ExpectBound 1, -1, 0.0#
5281             ExpectBound 2, -1, 0.0#
5282             ExpectBound 0, 1, 100.0#
5283             ExpectBound 1, 1, 60.0#
5284             ExpectBound 2, 1, 2.0#
5285             ExpectSheet "bend_radius", 1.0#
5286             ExpectSheet "k_factor", 0.44#
5287             ExpectSheet "thickness", 2.0#
        Case 39
5289             ExpectVolume 15000.0#
5290             ExpectBound 0, -1, 0.0#
5291             ExpectBound 1, -1, 0.0#
5292             ExpectBound 2, -1, 0.0#
5293             ExpectBound 0, 1, 100.0#
5294             ExpectBound 1, 1, 60.0#
5295             ExpectBound 2, 1, 2.5#
5296             ExpectSheet "bend_radius", 1.0#
5297             ExpectSheet "k_factor", 0.44#
5298             ExpectSheet "thickness", 2.5#
        Case 40
5300             ExpectVolume 15428.32#
5301             ExpectBound 0, -1, 0.0#
5302             ExpectBound 1, -1, 0.0#
5303             ExpectBound 2, -1, 0.0#
5304             ExpectBound 0, 1, 100.0#
5305             ExpectBound 2, 1, 20.0#
5306             ExpectSheet "bend_radius", 1.0#
5307             ExpectSheet "k_factor", 0.44#
5308             ExpectSheet "thickness", 2.0#
        Case 41
5310             ExpectVolume 16428.32#
5311             ExpectBound 0, -1, 0.0#
5312             ExpectBound 1, -1, 0.0#
5313             ExpectBound 2, -1, 0.0#
5314             ExpectBound 0, 1, 100.0#
5315             ExpectBound 2, 1, 25.0#
5316             ExpectSheet "bend_radius", 1.0#
5317             ExpectSheet "k_factor", 0.44#
5318             ExpectSheet "thickness", 2.0#
        Case 42
5320             ExpectSheet "bend_radius", 1.0#
5321             ExpectSheet "k_factor", 0.44#
5322             ExpectSheet "thickness", 2.0#
        Case 43
5324             ExpectSheet "bend_radius", 1.0#
5325             ExpectSheet "k_factor", 0.44#
5326             ExpectSheet "thickness", 2.0#
        Case 44
5328             ExpectSheet "bend_radius", 1.0#
5329             ExpectSheet "k_factor", 0.44#
5330             ExpectSheet "thickness", 2.0#
        Case 45
5332             ExpectBound 0, -1, 0.0#
5333             ExpectBound 1, -1, 0.0#
5334             ExpectBound 2, -1, 0.0#
5335             ExpectBound 0, 1, 100.0#
5336             ExpectBound 2, 1, 20.0#
5337             ExpectSheet "bend_radius", 1.0#
5338             ExpectSheet "k_factor", 0.44#
5339             ExpectSheet "thickness", 2.0#
        Case 46
5341             ExpectBound 0, -1, 0.0#
5342             ExpectBound 1, -1, 0.0#
5343             ExpectBound 2, -1, 0.0#
5344             ExpectBound 0, 1, 100.0#
5345             ExpectBound 2, 1, 20.0#
5346             ExpectSheet "bend_radius", 1.0#
5347             ExpectSheet "k_factor", 0.44#
5348             ExpectSheet "thickness", 2.0#
        Case 47
5350             ExpectVolume 15428.32#
5351             ExpectBound 0, -1, 0.0#
5352             ExpectBound 1, -1, 0.0#
5353             ExpectBound 2, -1, 0.0#
5354             ExpectBound 0, 1, 100.0#
5355             ExpectBound 2, 1, 20.0#
5356             ExpectSheet "bend_radius", 1.0#
5357             ExpectSheet "k_factor", 0.44#
5358             ExpectSheet "thickness", 2.0#
        Case 49
5360             ExpectBound 0, -1, 0.0#
5361             ExpectBound 1, -1, 0.0#
5362             ExpectBound 2, -1, 0.0#
5363             ExpectBound 2, 1, 20.0#
5364             ExpectSheet "bend_radius", 1.0#
5365             ExpectSheet "k_factor", 0.44#
5366             ExpectSheet "thickness", 2.0#
        Case 50
5368             ExpectBound 0, -1, 0.0#
5369             ExpectBound 1, -1, 0.0#
5370             ExpectBound 2, -1, 0.0#
5371             ExpectBound 2, 1, 20.0#
5372             ExpectSheet "bend_radius", 1.0#
5373             ExpectSheet "k_factor", 0.44#
5374             ExpectSheet "thickness", 2.0#
        Case 51
5376             ExpectBound 0, -1, 0.0#
5377             ExpectBound 1, -1, 0.0#
5378             ExpectBound 2, -1, 0.0#
5379             ExpectBound 2, 1, 20.0#
5380             ExpectSheet "bend_radius", 1.0#
5381             ExpectSheet "k_factor", 0.44#
5382             ExpectSheet "thickness", 2.0#
        Case 52
5384             ExpectBound 0, -1, 0.0#
5385             ExpectBound 1, -1, 0.0#
5386             ExpectBound 2, -1, 0.0#
5387             ExpectBound 2, 1, 20.0#
5388             ExpectSheet "bend_radius", 1.0#
5389             ExpectSheet "k_factor", 0.44#
5390             ExpectSheet "thickness", 2.0#
        Case 53
5392             ExpectBound 0, -1, 0.0#
5393             ExpectBound 1, -1, 0.0#
5394             ExpectBound 2, -1, 0.0#
5395             ExpectBound 2, 1, 20.0#
5396             ExpectSheet "bend_radius", 1.0#
5397             ExpectSheet "k_factor", 0.44#
5398             ExpectSheet "thickness", 2.0#
        Case 54
5400             ExpectBound 0, -1, 0.0#
5401             ExpectBound 1, -1, 0.0#
5402             ExpectBound 2, -1, 0.0#
5403             ExpectBound 2, 1, 20.0#
5404             ExpectSheet "bend_radius", 1.0#
5405             ExpectSheet "k_factor", 0.44#
5406             ExpectSheet "thickness", 2.0#
        Case 55
5408             ExpectVolume 16970.8#
5409             ExpectSheet "bend_radius", 1.0#
5410             ExpectSheet "k_factor", 0.44#
5411             ExpectSheet "thickness", 2.0#
        Case 56
5413             ExpectVolume 17027.88#
5414             ExpectSheet "bend_radius", 1.0#
5415             ExpectSheet "k_factor", 0.44#
5416             ExpectSheet "thickness", 2.0#
        Case 60
5418             ExpectVolume 16970.8#
5419             ExpectSheet "bend_radius", 1.0#
5420             ExpectSheet "k_factor", 0.44#
5421             ExpectSheet "thickness", 2.0#
        Case 61
5423             ExpectSheet "bend_radius", 1.0#
5424             ExpectSheet "k_factor", 0.44#
5425             ExpectSheet "thickness", 2.0#
        Case 62
5427             ExpectBound 0, -1, 0.0#
5428             ExpectBound 1, -1, 0.0#
5429             ExpectBound 2, -1, 0.0#
5430             ExpectBound 2, 1, 20.0#
5431             ExpectSheet "bend_radius", 1.0#
5432             ExpectSheet "k_factor", 0.44#
5433             ExpectSheet "thickness", 2.0#
        Case 63
5435             ExpectVolume 15428.32#
5436             ExpectSheet "bend_radius", 1.0#
5437             ExpectSheet "k_factor", 0.44#
5438             ExpectSheet "thickness", 2.0#
        Case 64
5440             ExpectVolume 15428.32#
5441             ExpectSheet "bend_radius", 1.0#
5442             ExpectSheet "k_factor", 0.44#
5443             ExpectSheet "thickness", 2.0#
        Case 65
5445             ExpectVolume 15428.32#
5446             ExpectSheet "bend_radius", 1.0#
5447             ExpectSheet "k_factor", 0.44#
5448             ExpectSheet "thickness", 2.0#
        Case 66
5450             ExpectVolume 15428.32#
5451             ExpectSheet "bend_radius", 1.0#
5452             ExpectSheet "k_factor", 0.44#
5453             ExpectSheet "thickness", 2.0#
        Case 67
5455             ExpectVolume 11996.14#
5456             ExpectBound 0, -1, 0.0#
5457             ExpectBound 1, -1, 0.0#
5458             ExpectBound 2, -1, 0.0#
5459             ExpectBound 0, 1, 100.0#
5460             ExpectBound 1, 1, 60.0#
5461             ExpectBound 2, 1, 2.0#
5462             ExpectSheet "bend_radius", 1.0#
5463             ExpectSheet "k_factor", 0.44#
5464             ExpectSheet "thickness", 2.0#
        Case 68
5466             ExpectVolume 11989.27#
5467             ExpectBound 0, -1, 0.0#
5468             ExpectBound 1, -1, 0.0#
5469             ExpectBound 2, -1, 0.0#
5470             ExpectBound 0, 1, 100.0#
5471             ExpectBound 1, 1, 60.0#
5472             ExpectBound 2, 1, 2.0#
5473             ExpectSheet "bend_radius", 1.0#
5474             ExpectSheet "k_factor", 0.44#
5475             ExpectSheet "thickness", 2.0#
        Case 69
5477             ExpectVolume 11984.55#
5478             ExpectBound 0, -1, 0.0#
5479             ExpectBound 1, -1, 0.0#
5480             ExpectBound 2, -1, 0.0#
5481             ExpectBound 0, 1, 100.0#
5482             ExpectBound 1, 1, 60.0#
5483             ExpectBound 2, 1, 2.0#
5484             ExpectSheet "bend_radius", 1.0#
5485             ExpectSheet "k_factor", 0.44#
5486             ExpectSheet "thickness", 2.0#
        Case 70
5488             ExpectVolume 11943.45#
5489             ExpectBound 0, -1, 0.0#
5490             ExpectBound 1, -1, 0.0#
5491             ExpectBound 2, -1, 0.0#
5492             ExpectBound 0, 1, 100.0#
5493             ExpectBound 1, 1, 60.0#
5494             ExpectBound 2, 1, 2.0#
5495             ExpectSheet "bend_radius", 1.0#
5496             ExpectSheet "k_factor", 0.44#
5497             ExpectSheet "thickness", 2.0#
        Case 71
5499             ExpectVolume 11830.35#
5500             ExpectBound 0, -1, 0.0#
5501             ExpectBound 1, -1, 0.0#
5502             ExpectBound 2, -1, 0.0#
5503             ExpectBound 0, 1, 100.0#
5504             ExpectBound 1, 1, 60.0#
5505             ExpectBound 2, 1, 2.0#
5506             ExpectSheet "bend_radius", 1.0#
5507             ExpectSheet "k_factor", 0.44#
5508             ExpectSheet "thickness", 2.0#
        Case 72
5510             ExpectVolume 11660.71#
5511             ExpectBound 0, -1, 0.0#
5512             ExpectBound 1, -1, 0.0#
5513             ExpectBound 2, -1, 0.0#
5514             ExpectBound 0, 1, 100.0#
5515             ExpectBound 1, 1, 60.0#
5516             ExpectBound 2, 1, 2.0#
5517             ExpectSheet "bend_radius", 1.0#
5518             ExpectSheet "k_factor", 0.44#
5519             ExpectSheet "thickness", 2.0#
        Case 73
5521             ExpectVolume 11660.71#
5522             ExpectBound 0, -1, 0.0#
5523             ExpectBound 1, -1, 0.0#
5524             ExpectBound 2, -1, 0.0#
5525             ExpectBound 0, 1, 100.0#
5526             ExpectBound 1, 1, 60.0#
5527             ExpectBound 2, 1, 2.0#
5528             ExpectSheet "bend_radius", 1.0#
5529             ExpectSheet "k_factor", 0.44#
5530             ExpectSheet "thickness", 2.0#
        Case 97
5532             ExpectVolume 791.888#
5533             ExpectBound 0, -1, -11.0#
5534             ExpectBound 1, -1, -0.997#
5535             ExpectBound 2, -1, -11.0#
5536             ExpectBound 0, 1, 11.0#
5537             ExpectBound 1, 1, 20.997#
5538             ExpectBound 2, 1, 11.0#
        Case 98
5540             ExpectVolume 791.888#
5541             ExpectBound 0, -1, -11.0#
5542             ExpectBound 1, -1, -20.997#
5543             ExpectBound 2, -1, -11.0#
5544             ExpectBound 0, 1, 11.0#
5545             ExpectBound 1, 1, 0.997#
5546             ExpectBound 2, 1, 11.0#
        Case 99
5548             ExpectVolume 791.888#
5549             ExpectBound 0, -1, -11.0#
5550             ExpectBound 1, -1, -0.997#
5551             ExpectBound 2, -1, -11.0#
5552             ExpectBound 0, 1, 11.0#
5553             ExpectBound 1, 1, 20.997#
5554             ExpectBound 2, 1, 11.0#
        Case 100
5556             ExpectVolume 791.888#
5557             ExpectBound 0, -1, -11.0#
5558             ExpectBound 1, -1, -0.997#
5559             ExpectBound 2, -1, -11.0#
5560             ExpectBound 0, 1, 11.0#
5561             ExpectBound 1, 1, 20.997#
5562             ExpectBound 2, 1, 11.0#
        Case 101
5564             ExpectVolume 791.888#
5565             ExpectBound 0, -1, -11.0#
5566             ExpectBound 1, -1, -0.997#
5567             ExpectBound 2, -1, -11.0#
5568             ExpectBound 0, 1, 11.0#
5569             ExpectBound 1, 1, 20.997#
5570             ExpectBound 2, 1, 11.0#
        Case 102
5572             ExpectVolume 1580.51#
5573             ExpectBound 1, -1, -1.0#
5574             ExpectBound 1, 1, 1.0#
5575             ExpectSize 0, 57.023#
5576             ExpectSize 1, 2.0#
5577             ExpectSize 2, 59.512#
        Case 103
5579             ExpectBound 1, -1, -0.997#
5580             ExpectBound 1, 1, 20.998#
5581             ExpectSize 0, 28.173#
5582             ExpectSize 1, 21.995#
5583             ExpectSize 2, 28.612#
        Case 104
5585             ExpectBound 0, -1, -11.0#
5586             ExpectBound 1, -1, -0.997#
5587             ExpectBound 2, -1, -11.0#
5588             ExpectBound 0, 1, 11.0#
5589             ExpectBound 2, 1, 11.0#
        Case 105
5591             ExpectVolume 9608.63#
5592             ExpectBound 0, -1, 0.0#
5593             ExpectBound 1, -1, 0.0#
5594             ExpectBound 2, -1, 0.0#
5595             ExpectBound 0, 1, 40.0#
5596             ExpectBound 1, 1, 30.0#
5597             ExpectBound 2, 1, 30.0#
    End Select
5599     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5603     Select Case index
        Case 9: CandidateCount = 4
        Case 10: CandidateCount = 4
        Case 49: CandidateCount = 4
        Case 50: CandidateCount = 4
        Case 51: CandidateCount = 4
        Case 52: CandidateCount = 4
        Case 53: CandidateCount = 4
        Case 54: CandidateCount = 4
        Case 55: CandidateCount = 4
        Case 56: CandidateCount = 4
        Case 60: CandidateCount = 4
        Case 61: CandidateCount = 4
        Case 62: CandidateCount = 4
        Case 86: CandidateCount = 5
        Case 97: CandidateCount = 9
        Case 98: CandidateCount = 9
        Case 99: CandidateCount = 9
        Case 100: CandidateCount = 9
        Case 101: CandidateCount = 9
        Case 102: CandidateCount = 9
        Case 103: CandidateCount = 9
        Case 104: CandidateCount = 3
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
5630     Select Case index
        Case 9
5632             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5633             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5634             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5635             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
5637             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5638             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5639             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5640             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 49
5642             If number = 1 Then CandidateName = "length-less-thickness"
5643             If number = 2 Then CandidateName = "profile-less-thickness"
5644             If number = 3 Then CandidateName = "offset-less-thickness"
5645             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5647             If number = 1 Then CandidateName = "length-less-thickness"
5648             If number = 2 Then CandidateName = "profile-less-thickness"
5649             If number = 3 Then CandidateName = "offset-less-thickness"
5650             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5652             If number = 1 Then CandidateName = "length-less-thickness"
5653             If number = 2 Then CandidateName = "profile-less-thickness"
5654             If number = 3 Then CandidateName = "offset-less-thickness"
5655             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5657             If number = 1 Then CandidateName = "length-less-thickness"
5658             If number = 2 Then CandidateName = "profile-less-thickness"
5659             If number = 3 Then CandidateName = "offset-less-thickness"
5660             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5662             If number = 1 Then CandidateName = "length-less-thickness"
5663             If number = 2 Then CandidateName = "profile-less-thickness"
5664             If number = 3 Then CandidateName = "offset-less-thickness"
5665             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5667             If number = 1 Then CandidateName = "length-less-thickness"
5668             If number = 2 Then CandidateName = "profile-less-thickness"
5669             If number = 3 Then CandidateName = "offset-less-thickness"
5670             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5672             If number = 1 Then CandidateName = "reverse-false"
5673             If number = 2 Then CandidateName = "reverse-true"
5674             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5675             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5677             If number = 1 Then CandidateName = "reverse-false"
5678             If number = 2 Then CandidateName = "reverse-true"
5679             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5680             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5682             If number = 1 Then CandidateName = "reverse-false"
5683             If number = 2 Then CandidateName = "reverse-true"
5684             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5685             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5687             If number = 1 Then CandidateName = "reverse-false"
5688             If number = 2 Then CandidateName = "reverse-true"
5689             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5690             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5692             If number = 1 Then CandidateName = "length-less-thickness"
5693             If number = 2 Then CandidateName = "profile-less-thickness"
5694             If number = 3 Then CandidateName = "offset-less-thickness"
5695             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5697             If number = 1 Then CandidateName = "edge-distance-align1"
5698             If number = 2 Then CandidateName = "edge-distance-align2"
5699             If number = 3 Then CandidateName = "face-distance-align1"
5700             If number = 4 Then CandidateName = "face-distance-align2"
5701             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5703             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5704             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5705             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5706             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5707             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5708             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5709             If number = 7 Then CandidateName = "edge-start-vertex"
5710             If number = 8 Then CandidateName = "curve-start-vertex"
5711             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 98
5713             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5714             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5715             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5716             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5717             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5718             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5719             If number = 7 Then CandidateName = "edge-start-vertex"
5720             If number = 8 Then CandidateName = "curve-start-vertex"
5721             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5723             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5724             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5725             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5726             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5727             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5728             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5729             If number = 7 Then CandidateName = "edge-start-vertex"
5730             If number = 8 Then CandidateName = "curve-start-vertex"
5731             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5733             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5734             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5735             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5736             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5737             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5738             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5739             If number = 7 Then CandidateName = "edge-start-vertex"
5740             If number = 8 Then CandidateName = "curve-start-vertex"
5741             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5743             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5744             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5745             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5746             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5747             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5748             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5749             If number = 7 Then CandidateName = "edge-start-vertex"
5750             If number = 8 Then CandidateName = "curve-start-vertex"
5751             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5753             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5754             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5755             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5756             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5757             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5758             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5759             If number = 7 Then CandidateName = "edge-start-vertex"
5760             If number = 8 Then CandidateName = "curve-start-vertex"
5761             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5763             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5764             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5765             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5766             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5767             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5768             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5769             If number = 7 Then CandidateName = "edge-start-vertex"
5770             If number = 8 Then CandidateName = "curve-start-vertex"
5771             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5773             If number = 1 Then CandidateName = "segments-only-height-pitch"
5774             If number = 2 Then CandidateName = "first-pitch-before-insert"
5775             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5780     Select Case index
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
5892     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5896     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5902     Select Case index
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
5978             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5979             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5981             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5982             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5984             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5985             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5987             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5988             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5990             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5991             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5993             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5994             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5996             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5997             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5999             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6000             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6002             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6003             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6005             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6006             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6008             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6009             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6011             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6012             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
6014             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6015             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6017             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6018             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6020             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6021             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6023             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6024             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
6026             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6027             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6029             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6030             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6032             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6033             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6035             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6036             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6038             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6039             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6041             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6042             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6044             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6045             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
6056             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6061     Select Case index
        Case 74: DependencyIds = "P01a,P02a"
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
        Case 85: DependencyIds = "P03a,P16a"
        Case 86: DependencyIds = "P03a,P16a"
        Case 87: DependencyIds = "P01a,P16a"
        Case 88: DependencyIds = "P01a,P16a"
        Case 89: DependencyIds = "P01a,P02a"
        Case 90: DependencyIds = "P01a,P02a"
        Case 91: DependencyIds = "P01a,P02a"
        Case 92: DependencyIds = "P01a,P02a"
        Case 93: DependencyIds = "P01a,P02a"
        Case 94: DependencyIds = "P01a,P02a"
        Case 95: DependencyIds = "P01a,P02a"
        Case 96: DependencyIds = "P01a,P02a"
        Case 106: DependencyIds = "D04a"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6094     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6097     doc.ClearSelection2 True
6098     StartSketch "XY", Nothing, 0.0#
6099     p = LocalPoint(0.0#, 0.0#, 0.0#)
6100     q = p
6101     p(0) = p(0) - 0.01#
6102     p(1) = p(1) - 0.015#
6103     q(0) = q(0) + 0.01#
6104     q(1) = q(1) + 0.015#
6105     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6106     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6108     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6109     EndEntity
6110     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6111     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6112     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6116     doc.SketchManager.InsertSketch True
6117     Set feature = NewestFeature()
6118     Remember "0", feature
6119     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6122     doc.ClearSelection2 True
6123     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6125     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6127     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6128     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6136     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6139     doc.ClearSelection2 True
6140     StartSketch "XY", Nothing, 0.0#
6141     p = LocalPoint(0.0#, 0.0#, 0.0#)
6142     q = p
6143     p(0) = p(0) - 0.01#
6144     p(1) = p(1) - 0.015#
6145     q(0) = q(0) + 0.01#
6146     q(1) = q(1) + 0.015#
6147     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6148     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6150     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6151     EndEntity
6152     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6153     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6154     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6156     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6158     doc.SketchManager.InsertSketch True
6159     Set feature = NewestFeature()
6160     Remember "0", feature
6161     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6164     doc.ClearSelection2 True
6165     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6167     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6169     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6170     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6179     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6182     doc.ClearSelection2 True
6183     StartSketch "XZ", Nothing, 0.0#
6184     p = LocalPoint(0.02#, 0.0#, 0.0#)
6185     q = LocalPoint(0.03#, 0.0#, 0.04#)
6186     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6187     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6189     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6190     EndEntity
6191     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6192     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6193     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6195     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6197     doc.SketchManager.InsertSketch True
6198     Set feature = NewestFeature()
6199     Remember "0", feature
6200     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6203     doc.ClearSelection2 True
6204     Set feature = Ref("last")
6205     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6207     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6209     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6211     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6213     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6214     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6223     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6226     doc.ClearSelection2 True
6227     StartSketch "XZ", Nothing, 0.0#
6228     p = LocalPoint(0.02#, 0.0#, 0.0#)
6229     q = LocalPoint(0.03#, 0.0#, 0.04#)
6230     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6231     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6233     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6234     EndEntity
6235     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6236     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6237     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6239     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6241     doc.SketchManager.InsertSketch True
6242     Set feature = NewestFeature()
6243     Remember "0", feature
6244     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6247     doc.ClearSelection2 True
6248     Set feature = Ref("last")
6249     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6253     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6255     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6257     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6258     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6267     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6270     doc.ClearSelection2 True
6271     StartSketch "XY", Nothing, 0.0#
6272     p = LocalPoint(0.0#, 0.0#, 0.0#)
6273     q = p
6274     p(0) = p(0) - 0.01#
6275     p(1) = p(1) - 0.015#
6276     q(0) = q(0) + 0.01#
6277     q(1) = q(1) + 0.015#
6278     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6279     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6281     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6282     EndEntity
6283     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6284     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6285     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6289     doc.SketchManager.InsertSketch True
6290     Set feature = NewestFeature()
6291     Remember "0", feature
6292     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6295     doc.ClearSelection2 True
6296     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6298     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6300     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6301     Remember "1", feature
6302     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6305     doc.ClearSelection2 True
6306     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6307     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6309     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6310     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6319     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6322     doc.ClearSelection2 True
6323     StartSketch "XY", Nothing, 0.0#
6324     p = LocalPoint(0.0#, 0.0#, 0.0#)
6325     q = p
6326     p(0) = p(0) - 0.01#
6327     p(1) = p(1) - 0.015#
6328     q(0) = q(0) + 0.01#
6329     q(1) = q(1) + 0.015#
6330     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6331     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6333     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6334     EndEntity
6335     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6336     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6337     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6339     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6341     doc.SketchManager.InsertSketch True
6342     Set feature = NewestFeature()
6343     Remember "0", feature
6344     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6347     doc.ClearSelection2 True
6348     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6350     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6352     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6353     Remember "1", feature
6354     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6357     doc.ClearSelection2 True
6358     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6359     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6361     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6362     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6370     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6373     doc.ClearSelection2 True
6374     StartSketch "XY", Nothing, 0.0#
6375     p = LocalPoint(0.0#, 0.0#, 0.0#)
6376     q = p
6377     p(0) = p(0) - 0.01#
6378     p(1) = p(1) - 0.015#
6379     q(0) = q(0) + 0.01#
6380     q(1) = q(1) + 0.015#
6381     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6382     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6384     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6385     EndEntity
6386     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6387     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6388     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6390     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6392     doc.SketchManager.InsertSketch True
6393     Set feature = NewestFeature()
6394     Remember "0", feature
6395     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6398     doc.ClearSelection2 True
6399     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6401     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6403     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6404     Remember "1", feature
6405     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6408     doc.ClearSelection2 True
6409     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6411     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6412     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6413     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6421     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6424     doc.ClearSelection2 True
6425     StartSketch "XY", Nothing, 0.0#
6426     p = LocalPoint(0.0#, 0.0#, 0.0#)
6427     q = p
6428     p(0) = p(0) - 0.01#
6429     p(1) = p(1) - 0.015#
6430     q(0) = q(0) + 0.01#
6431     q(1) = q(1) + 0.015#
6432     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6433     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6435     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6436     EndEntity
6437     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6438     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6439     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6441     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6443     doc.SketchManager.InsertSketch True
6444     Set feature = NewestFeature()
6445     Remember "0", feature
6446     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6449     doc.ClearSelection2 True
6450     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6452     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6454     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6455     Remember "1", feature
6456     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6459     doc.ClearSelection2 True
6460     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6462     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6463     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6464     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6472     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6475     doc.ClearSelection2 True
6476     StartSketch "XY", Nothing, 0.0#
6477     p = LocalPoint(0.0#, 0.0#, 0.0#)
6478     q = p
6479     p(0) = p(0) - 0.01#
6480     p(1) = p(1) - 0.015#
6481     q(0) = q(0) + 0.01#
6482     q(1) = q(1) + 0.015#
6483     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6484     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6486     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6487     EndEntity
6488     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6489     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6490     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6492     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6494     doc.SketchManager.InsertSketch True
6495     Set feature = NewestFeature()
6496     Remember "0", feature
6497     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6500     doc.ClearSelection2 True
6501     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6503     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6505     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6506     Remember "1", feature
6507     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6510     doc.ClearSelection2 True
6511     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6512     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6514     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6515     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6516     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6526     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6529     doc.ClearSelection2 True
6530     StartSketch "XY", Nothing, 0.0#
6531     p = LocalPoint(0.0#, 0.0#, 0.0#)
6532     q = p
6533     p(0) = p(0) - 0.01#
6534     p(1) = p(1) - 0.015#
6535     q(0) = q(0) + 0.01#
6536     q(1) = q(1) + 0.015#
6537     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6538     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6540     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6541     EndEntity
6542     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6543     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6544     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6546     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6548     doc.SketchManager.InsertSketch True
6549     Set feature = NewestFeature()
6550     Remember "0", feature
6551     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6554     doc.ClearSelection2 True
6555     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6557     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6559     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6560     Remember "1", feature
6561     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6564     doc.ClearSelection2 True
6565     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6566     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6567     If Not IsFilletCandidate(probeCandidate) Then
6568         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6569         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6571         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6572         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6573         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6575         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6577     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6578     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6588     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6591     doc.ClearSelection2 True
6592     StartSketch "XY", Nothing, 0.0#
6593     p = LocalPoint(0.0#, 0.0#, 0.0#)
6594     q = p
6595     p(0) = p(0) - 0.01#
6596     p(1) = p(1) - 0.015#
6597     q(0) = q(0) + 0.01#
6598     q(1) = q(1) + 0.015#
6599     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6600     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6602     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6603     EndEntity
6604     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6605     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6606     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6608     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6610     doc.SketchManager.InsertSketch True
6611     Set feature = NewestFeature()
6612     Remember "0", feature
6613     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6616     doc.ClearSelection2 True
6617     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6619     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6621     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6622     Remember "1", feature
6623     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6626     doc.ClearSelection2 True
6627     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6628     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6629     If Not IsFilletCandidate(probeCandidate) Then
6630         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6631         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6633         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6634         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6635         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6637         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6639     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6640     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6648     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6651     doc.ClearSelection2 True
6652     StartSketch "XY", Nothing, 0.0#
6653     p = LocalPoint(0.0#, 0.0#, 0.0#)
6654     q = p
6655     p(0) = p(0) - 0.01#
6656     p(1) = p(1) - 0.015#
6657     q(0) = q(0) + 0.01#
6658     q(1) = q(1) + 0.015#
6659     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6660     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6662     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6663     EndEntity
6664     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6665     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6666     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6670     doc.SketchManager.InsertSketch True
6671     Set feature = NewestFeature()
6672     Remember "0", feature
6673     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6676     doc.ClearSelection2 True
6677     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6679     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6681     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6682     Remember "1", feature
6683     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6686     doc.ClearSelection2 True
6687     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6689     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6690     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6691     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6699     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6702     doc.ClearSelection2 True
6703     StartSketch "XY", Nothing, 0.0#
6704     p = LocalPoint(0.0#, 0.0#, 0.0#)
6705     q = p
6706     p(0) = p(0) - 0.01#
6707     p(1) = p(1) - 0.015#
6708     q(0) = q(0) + 0.01#
6709     q(1) = q(1) + 0.015#
6710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6711     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6713     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6714     EndEntity
6715     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6716     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6717     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6719     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6721     doc.SketchManager.InsertSketch True
6722     Set feature = NewestFeature()
6723     Remember "0", feature
6724     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6727     doc.ClearSelection2 True
6728     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6730     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6732     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6733     Remember "1", feature
6734     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
6738     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6740     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6741     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6742     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6750     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6753     doc.ClearSelection2 True
6754     StartSketch "XY", Nothing, 0.0#
6755     p = LocalPoint(0.0#, 0.0#, 0.0#)
6756     q = p
6757     p(0) = p(0) - 0.01#
6758     p(1) = p(1) - 0.015#
6759     q(0) = q(0) + 0.01#
6760     q(1) = q(1) + 0.015#
6761     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6762     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6764     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6765     EndEntity
6766     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6767     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6768     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6770     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6772     doc.SketchManager.InsertSketch True
6773     Set feature = NewestFeature()
6774     Remember "0", feature
6775     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6778     doc.ClearSelection2 True
6779     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6781     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6783     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6784     Remember "1", feature
6785     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6788     doc.ClearSelection2 True
6789     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6790     If swMajor >= 34 Then
6791         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6793         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6796         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6798     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6799     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6807     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6810     doc.ClearSelection2 True
6811     StartSketch "XY", Nothing, 0.0#
6812     p = LocalPoint(0.0#, 0.0#, 0.0#)
6813     q = p
6814     p(0) = p(0) - 0.01#
6815     p(1) = p(1) - 0.015#
6816     q(0) = q(0) + 0.01#
6817     q(1) = q(1) + 0.015#
6818     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6819     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6821     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6822     EndEntity
6823     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6824     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6825     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6829     doc.SketchManager.InsertSketch True
6830     Set feature = NewestFeature()
6831     Remember "0", feature
6832     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6835     doc.ClearSelection2 True
6836     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6838     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6840     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6841     Remember "1", feature
6842     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6845     doc.ClearSelection2 True
6846     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6847     If swMajor >= 34 Then
6848         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6850         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6853         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6855     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6856     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6864     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6867     doc.ClearSelection2 True
6868     StartSketch "XY", Nothing, 0.0#
6869     p = LocalPoint(0.0#, 0.0#, 0.0#)
6870     q = p
6871     p(0) = p(0) - 0.01#
6872     p(1) = p(1) - 0.015#
6873     q(0) = q(0) + 0.01#
6874     q(1) = q(1) + 0.015#
6875     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6876     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6878     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6879     EndEntity
6880     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6881     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6882     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6884     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6886     doc.SketchManager.InsertSketch True
6887     Set feature = NewestFeature()
6888     Remember "0", feature
6889     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6892     doc.ClearSelection2 True
6893     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6895     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6897     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6898     Remember "1", feature
6899     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6902     doc.ClearSelection2 True
6903     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6904     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6905     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6913     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6916     doc.ClearSelection2 True
6917     StartSketch "XY", Nothing, 0.0#
6918     p = LocalPoint(0.0#, 0.0#, 0.0#)
6919     q = p
6920     p(0) = p(0) - 0.01#
6921     p(1) = p(1) - 0.015#
6922     q(0) = q(0) + 0.01#
6923     q(1) = q(1) + 0.015#
6924     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6925     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6927     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6928     EndEntity
6929     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6930     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6931     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6933     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6935     doc.SketchManager.InsertSketch True
6936     Set feature = NewestFeature()
6937     Remember "0", feature
6938     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6941     doc.ClearSelection2 True
6942     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6944     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6946     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6947     Remember "1", feature
6948     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6951     doc.ClearSelection2 True
6952     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6953     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6954     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6962     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6965     doc.ClearSelection2 True
6966     StartSketch "XY", Nothing, 0.0#
6967     p = LocalPoint(0.0#, 0.0#, 0.0#)
6968     q = p
6969     p(0) = p(0) - 0.01#
6970     p(1) = p(1) - 0.015#
6971     q(0) = q(0) + 0.01#
6972     q(1) = q(1) + 0.015#
6973     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6974     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6976     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6977     EndEntity
6978     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6979     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6980     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6982     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6984     doc.SketchManager.InsertSketch True
6985     Set feature = NewestFeature()
6986     Remember "0", feature
6987     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6990     doc.ClearSelection2 True
6991     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6993     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6995     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6996     Remember "1", feature
6997     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7000     doc.ClearSelection2 True
7001     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7003     doc.InsertFeatureShell 0.0015#, False
7004     Set feature = NewestFeature()
7005     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7007     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7008     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7016     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7019     doc.ClearSelection2 True
7020     StartSketch "XY", Nothing, 0.0#
7021     p = LocalPoint(0.0#, 0.0#, 0.0#)
7022     q = p
7023     p(0) = p(0) - 0.01#
7024     p(1) = p(1) - 0.015#
7025     q(0) = q(0) + 0.01#
7026     q(1) = q(1) + 0.015#
7027     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7028     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7030     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7031     EndEntity
7032     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7033     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7034     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7036     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7038     doc.SketchManager.InsertSketch True
7039     Set feature = NewestFeature()
7040     Remember "0", feature
7041     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7044     doc.ClearSelection2 True
7045     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7047     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7049     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7050     Remember "1", feature
7051     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7054     doc.ClearSelection2 True
7055     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7057     doc.InsertFeatureShell 0.002#, False
7058     Set feature = NewestFeature()
7059     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7061     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7062     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7073     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7076     doc.ClearSelection2 True
7077     StartSketch "XY", Nothing, 0.0#
7078     p = LocalPoint(0.0#, 0.0#, 0.0#)
7079     q = LocalPoint(0.06#, 0.04#, 0.0#)
7080     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7081     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7083     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7084     EndEntity
7085     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7086     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7087     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7089     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7091     doc.SketchManager.InsertSketch True
7092     Set feature = NewestFeature()
7093     Remember "0", feature
7094     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7097     doc.ClearSelection2 True
7098     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7100     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7102     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7103     Remember "1", feature
7104     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7107     doc.ClearSelection2 True
7108     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7109     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7111     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7112     Remember "hole", feature
7113     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7116     doc.ClearSelection2 True
7117     Set axis1 = WorldAxis(1, 0, 0)
7118     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7120     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7122     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7124     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7125     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7127     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7129     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7130     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
7145     StartSketch "XY", Nothing, 0.0#
7146     p = LocalPoint(0.0#, 0.0#, 0.0#)
7147     q = LocalPoint(0.06#, 0.04#, 0.0#)
7148     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7149     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7151     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7152     EndEntity
7153     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7154     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7155     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7157     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7159     doc.SketchManager.InsertSketch True
7160     Set feature = NewestFeature()
7161     Remember "0", feature
7162     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7165     doc.ClearSelection2 True
7166     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7168     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7170     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7171     Remember "1", feature
7172     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7175     doc.ClearSelection2 True
7176     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7177     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7179     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7180     Remember "hole", feature
7181     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7184     doc.ClearSelection2 True
7185     Set axis1 = WorldAxis(1, 0, 0)
7186     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7188     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7190     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7192     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7193     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7195     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7197     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7198     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7207     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7210     doc.ClearSelection2 True
7211     StartSketch "XY", Nothing, 0.0#
7212     p = LocalPoint(0.0#, 0.0#, 0.0#)
7213     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7214     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7216     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7217     EndEntity
7218     Require segment, "Sketch entity creation failed"
7219     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7223     doc.SketchManager.InsertSketch True
7224     Set feature = NewestFeature()
7225     Remember "0", feature
7226     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7229     doc.ClearSelection2 True
7230     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7232     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7234     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7235     Remember "1", feature
7236     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7239     doc.ClearSelection2 True
7240     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7241     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7243     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7244     Remember "hole", feature
7245     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7248     doc.ClearSelection2 True
7249     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7253     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7254     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7256     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7258     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7259     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7268     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7271     doc.ClearSelection2 True
7272     StartSketch "XY", Nothing, 0.0#
7273     p = LocalPoint(0.0#, 0.0#, 0.0#)
7274     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7275     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7277     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7278     EndEntity
7279     Require segment, "Sketch entity creation failed"
7280     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7282     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7284     doc.SketchManager.InsertSketch True
7285     Set feature = NewestFeature()
7286     Remember "0", feature
7287     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7290     doc.ClearSelection2 True
7291     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7293     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7295     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7296     Remember "1", feature
7297     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7300     doc.ClearSelection2 True
7301     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7302     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7304     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7305     Remember "hole", feature
7306     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7309     doc.ClearSelection2 True
7310     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7314     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7315     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7317     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7319     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7320     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7328     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7331     doc.ClearSelection2 True
7332     StartSketch "XY", Nothing, 0.0#
7333     p = LocalPoint(0.0#, 0.0#, 0.0#)
7334     q = p
7335     p(0) = p(0) - 0.01#
7336     p(1) = p(1) - 0.015#
7337     q(0) = q(0) + 0.01#
7338     q(1) = q(1) + 0.015#
7339     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7340     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7342     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7343     EndEntity
7344     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7345     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7346     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7348     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7350     doc.SketchManager.InsertSketch True
7351     Set feature = NewestFeature()
7352     Remember "0", feature
7353     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7356     doc.ClearSelection2 True
7357     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7359     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7361     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7362     Remember "1", feature
7363     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7366     doc.ClearSelection2 True
7367     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7368     p = LocalPoint(0.0#, 0.015#, 0.005#)
7369     q = p
7370     p(0) = p(0) - 0.0025#
7371     p(1) = p(1) - 0.0025#
7372     q(0) = q(0) + 0.0025#
7373     q(1) = q(1) + 0.0025#
7374     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
7387     Remember "boss_profile", feature
7388     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7391     doc.ClearSelection2 True
7392     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7394     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7396     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7397     Remember "boss", feature
7398     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7401     doc.ClearSelection2 True
7402     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7404     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7406     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7407     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7409     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7411     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7412     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7420     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7423     doc.ClearSelection2 True
7424     StartSketch "XY", Nothing, 0.0#
7425     p = LocalPoint(0.0#, 0.0#, 0.0#)
7426     q = p
7427     p(0) = p(0) - 0.01#
7428     p(1) = p(1) - 0.015#
7429     q(0) = q(0) + 0.01#
7430     q(1) = q(1) + 0.015#
7431     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7432     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7434     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7435     EndEntity
7436     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7437     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7438     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7440     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7442     doc.SketchManager.InsertSketch True
7443     Set feature = NewestFeature()
7444     Remember "0", feature
7445     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7448     doc.ClearSelection2 True
7449     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7451     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7453     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7454     Remember "1", feature
7455     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7458     doc.ClearSelection2 True
7459     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7460     p = LocalPoint(0.0#, 0.015#, 0.005#)
7461     q = p
7462     p(0) = p(0) - 0.003#
7463     p(1) = p(1) - 0.0025#
7464     q(0) = q(0) + 0.003#
7465     q(1) = q(1) + 0.0025#
7466     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7467     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7469     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7470     EndEntity
7471     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7472     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7473     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7475     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7477     doc.SketchManager.InsertSketch True
7478     Set feature = NewestFeature()
7479     Remember "boss_profile", feature
7480     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7483     doc.ClearSelection2 True
7484     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7486     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7488     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7489     Remember "boss", feature
7490     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7493     doc.ClearSelection2 True
7494     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7496     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7498     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7499     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7501     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7503     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7504     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7513     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7516     doc.ClearSelection2 True
7517     StartSketch "XY", Nothing, 0.0#
7518     p = LocalPoint(0.0#, 0.0#, 0.0#)
7519     q = LocalPoint(0.03#, 0.0#, 0.0#)
7520     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7521     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7523     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7524     EndEntity
7525     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7527     segment.ConstructionGeometry = False
7528     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7529     p = LocalPoint(0.03#, 0.0#, 0.0#)
7530     q = LocalPoint(0.04#, 0.01#, 0.0#)
7531     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7533     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7535     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7536     EndEntity
7537     Require segment, "Sketch entity creation failed"
7538     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7539     p = LocalPoint(0.04#, 0.01#, 0.0#)
7540     q = LocalPoint(0.04#, 0.03#, 0.0#)
7541     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7542     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7544     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7545     EndEntity
7546     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7548     segment.ConstructionGeometry = False
7549     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7551     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7553     doc.SketchManager.InsertSketch True
7554     Set feature = NewestFeature()
7555     Remember "path", feature
7556     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7559     doc.ClearSelection2 True
7560     StartSketch "YZ", Nothing, 0.0#
7561     p = LocalPoint(0.0#, 0.0#, 0.0#)
7562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7563     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7565     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7566     EndEntity
7567     Require segment, "Sketch entity creation failed"
7568     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7572     doc.SketchManager.InsertSketch True
7573     Set feature = NewestFeature()
7574     Remember "profile", feature
7575     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7578     doc.ClearSelection2 True
7579     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7581     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7582     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7584     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7586     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7587     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7596     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7599     doc.ClearSelection2 True
7600     StartSketch "XY", Nothing, 0.0#
7601     p = LocalPoint(0.0#, 0.0#, 0.0#)
7602     q = LocalPoint(0.03#, 0.0#, 0.0#)
7603     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7604     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7606     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7607     EndEntity
7608     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7610     segment.ConstructionGeometry = False
7611     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7612     p = LocalPoint(0.03#, 0.0#, 0.0#)
7613     q = LocalPoint(0.04#, 0.01#, 0.0#)
7614     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7615     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7616     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7618     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7619     EndEntity
7620     Require segment, "Sketch entity creation failed"
7621     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7622     p = LocalPoint(0.04#, 0.01#, 0.0#)
7623     q = LocalPoint(0.04#, 0.03#, 0.0#)
7624     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7625     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7627     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7628     EndEntity
7629     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7631     segment.ConstructionGeometry = False
7632     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7636     doc.SketchManager.InsertSketch True
7637     Set feature = NewestFeature()
7638     Remember "path", feature
7639     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7642     doc.ClearSelection2 True
7643     StartSketch "YZ", Nothing, 0.0#
7644     p = LocalPoint(0.0#, 0.0#, 0.0#)
7645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7646     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7648     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7649     EndEntity
7650     Require segment, "Sketch entity creation failed"
7651     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7655     doc.SketchManager.InsertSketch True
7656     Set feature = NewestFeature()
7657     Remember "profile", feature
7658     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7661     doc.ClearSelection2 True
7662     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7664     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7665     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7667     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7669     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7670     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7679     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7682     doc.ClearSelection2 True
7683     StartSketch "XY", Nothing, 0.0#
7684     p = LocalPoint(0.0#, 0.0#, 0.0#)
7685     q = p
7686     p(0) = p(0) - 0.01#
7687     p(1) = p(1) - 0.01#
7688     q(0) = q(0) + 0.01#
7689     q(1) = q(1) + 0.01#
7690     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7691     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7693     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7694     EndEntity
7695     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7696     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7697     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7701     doc.SketchManager.InsertSketch True
7702     Set feature = NewestFeature()
7703     Remember "bottom", feature
7704     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7707     doc.ClearSelection2 True
7708     StartSketch "XY", Nothing, 0.03#
7709     p = LocalPoint(0.0#, 0.0#, 0.03#)
7710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7711     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7713     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7714     EndEntity
7715     Require segment, "Sketch entity creation failed"
7716     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7720     doc.SketchManager.InsertSketch True
7721     Set feature = NewestFeature()
7722     Remember "top", feature
7723     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7726     doc.ClearSelection2 True
7727     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7729     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7730     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7732     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7734     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7735     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7744     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7747     doc.ClearSelection2 True
7748     StartSketch "XY", Nothing, 0.0#
7749     p = LocalPoint(0.0#, 0.0#, 0.0#)
7750     q = p
7751     p(0) = p(0) - 0.01#
7752     p(1) = p(1) - 0.01#
7753     q(0) = q(0) + 0.01#
7754     q(1) = q(1) + 0.01#
7755     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7756     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7758     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7759     EndEntity
7760     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7761     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7762     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7764     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7766     doc.SketchManager.InsertSketch True
7767     Set feature = NewestFeature()
7768     Remember "bottom", feature
7769     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7772     doc.ClearSelection2 True
7773     StartSketch "XY", Nothing, 0.04#
7774     p = LocalPoint(0.0#, 0.0#, 0.04#)
7775     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7776     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7778     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7779     EndEntity
7780     Require segment, "Sketch entity creation failed"
7781     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7783     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7785     doc.SketchManager.InsertSketch True
7786     Set feature = NewestFeature()
7787     Remember "top", feature
7788     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7791     doc.ClearSelection2 True
7792     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7794     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7795     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7797     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7799     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7800     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7809     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7812     doc.ClearSelection2 True
7813     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7815     Set feature = doc.FirstFeature()
7816     Remember "0", feature
7817     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7820     doc.ClearSelection2 True
7821     StartSketch "XY", Nothing, 0.0#
7822     p = LocalPoint(0.0#, 0.0#, 0.0#)
7823     q = p
7824     p(0) = p(0) - 0.01#
7825     p(1) = p(1) - 0.015#
7826     q(0) = q(0) + 0.01#
7827     q(1) = q(1) + 0.015#
7828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7829     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7831     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7832     EndEntity
7833     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7834     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7835     Set widthDimension = lastDimension
7836     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7838     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7840     doc.SketchManager.InsertSketch True
7841     Set feature = NewestFeature()
7842     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7843     Set widthDimension = Nothing
7844     Remember "1", feature
7845     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7848     doc.ClearSelection2 True
7849     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7851     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7853     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7854     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7856     Set display = feature.GetFirstDisplayDimension()
7857     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7859     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7860     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7869     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7872     doc.ClearSelection2 True
7873     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7875     Set feature = doc.FirstFeature()
7876     Remember "0", feature
7877     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7880     doc.ClearSelection2 True
7881     StartSketch "XY", Nothing, 0.0#
7882     p = LocalPoint(0.0#, 0.0#, 0.0#)
7883     q = p
7884     p(0) = p(0) - 0.0125#
7885     p(1) = p(1) - 0.015#
7886     q(0) = q(0) + 0.0125#
7887     q(1) = q(1) + 0.015#
7888     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7889     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7891     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7892     EndEntity
7893     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7894     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7895     Set widthDimension = lastDimension
7896     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7898     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7900     doc.SketchManager.InsertSketch True
7901     Set feature = NewestFeature()
7902     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7903     Set widthDimension = Nothing
7904     Remember "1", feature
7905     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7908     doc.ClearSelection2 True
7909     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7911     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7913     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7914     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7916     Set display = feature.GetFirstDisplayDimension()
7917     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7919     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7920     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7927     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7930     doc.ClearSelection2 True
7931     StartSketch "XY", Nothing, 0.015#
7932     p = LocalPoint(0.0#, 0.0#, 0.015#)
7933     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7934     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7936     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7937     EndEntity
7938     Require segment, "Sketch entity creation failed"
7939     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7941     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7943     doc.SketchManager.InsertSketch True
7944     Set feature = NewestFeature()
7945     Remember "0", feature
7946     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7949     doc.ClearSelection2 True
7950     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7952     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7954     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7955     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7962     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7965     doc.ClearSelection2 True
7966     StartSketch "XY", Nothing, 0.02#
7967     p = LocalPoint(0.0#, 0.0#, 0.02#)
7968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7969     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7971     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7972     EndEntity
7973     Require segment, "Sketch entity creation failed"
7974     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7976     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7978     doc.SketchManager.InsertSketch True
7979     Set feature = NewestFeature()
7980     Remember "0", feature
7981     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7984     doc.ClearSelection2 True
7985     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7987     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7989     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7990     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7998     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8001     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8003     doc.SketchManager.Insert3DSketch True
8004     p = Array(0.0#, 0.0#, 0.0#)
8005     q = Array(0.02#, 0.0#, 0.0#)
8006     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8007     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8009     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8010     EndEntity
8011     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8013     segment.ConstructionGeometry = False
8014     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8015     p = Array(0.02#, 0.0#, 0.0#)
8016     q = Array(0.02#, 0.02#, 0.01#)
8017     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8018     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8020     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8021     EndEntity
8022     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8024     segment.ConstructionGeometry = False
8025     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8027     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8029     doc.SketchManager.Insert3DSketch True
8030     Set feature = NewestFeature()
8031     Remember "path", feature
8032     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8035     doc.ClearSelection2 True
8036     StartSketch "YZ", Nothing, 0.0#
8037     p = LocalPoint(0.0#, 0.0#, 0.0#)
8038     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8039     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8041     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8042     EndEntity
8043     Require segment, "Sketch entity creation failed"
8044     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8048     doc.SketchManager.InsertSketch True
8049     Set feature = NewestFeature()
8050     Remember "profile", feature
8051     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8054     doc.ClearSelection2 True
8055     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8057     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8058     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8060     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8062     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8063     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8071     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8074     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8076     doc.SketchManager.Insert3DSketch True
8077     p = Array(0.0#, 0.0#, 0.0#)
8078     q = Array(0.02#, 0.0#, 0.0#)
8079     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8080     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8082     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8083     EndEntity
8084     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8086     segment.ConstructionGeometry = False
8087     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8088     p = Array(0.02#, 0.0#, 0.0#)
8089     q = Array(0.02#, 0.02#, 0.015#)
8090     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8091     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8093     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8094     EndEntity
8095     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8097     segment.ConstructionGeometry = False
8098     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8100     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8102     doc.SketchManager.Insert3DSketch True
8103     Set feature = NewestFeature()
8104     Remember "path", feature
8105     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8108     doc.ClearSelection2 True
8109     StartSketch "YZ", Nothing, 0.0#
8110     p = LocalPoint(0.0#, 0.0#, 0.0#)
8111     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8112     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8114     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8115     EndEntity
8116     Require segment, "Sketch entity creation failed"
8117     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8119     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8121     doc.SketchManager.InsertSketch True
8122     Set feature = NewestFeature()
8123     Remember "profile", feature
8124     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8127     doc.ClearSelection2 True
8128     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8130     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8131     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8133     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8135     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8136     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
8156     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8180     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8183     doc.ClearSelection2 True
8184     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8186     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8188     doc.GraphicsRedraw2
8189     Set feature = lastFeature
8190     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8199     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8202     doc.ClearSelection2 True
8203     StartSketch "XY", Nothing, 0.0#
8204     p = LocalPoint(0.0#, 0.0#, 0.0#)
8205     q = p
8206     p(0) = p(0) - 0.01#
8207     p(1) = p(1) - 0.015#
8208     q(0) = q(0) + 0.01#
8209     q(1) = q(1) + 0.015#
8210     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8211     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8213     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8214     EndEntity
8215     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8216     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8217     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8219     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8221     doc.SketchManager.InsertSketch True
8222     Set feature = NewestFeature()
8223     Remember "0", feature
8224     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8227     doc.ClearSelection2 True
8228     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8230     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8232     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8233     Remember "1", feature
8234     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8237     doc.ClearSelection2 True
8238     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8240     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8242     doc.GraphicsRedraw2
8243     Set feature = lastFeature
8244     Remember "2", feature
8245     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8248     doc.ClearSelection2 True
8249     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8251     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8253     doc.GraphicsRedraw2
8254     Set feature = lastFeature
8255     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8262     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8265     doc.ClearSelection2 True
8266     StartSketch "XY", Nothing, 0.0#
8267     p = LocalPoint(0.0#, 0.0#, 0.0#)
8268     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
8269     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8271     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8272     EndEntity
8273     Require segment, "Sketch entity creation failed"
8274     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8278     doc.SketchManager.InsertSketch True
8279     Set feature = NewestFeature()
8280     Remember "0", feature
8281     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8284     doc.ClearSelection2 True
8285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8290     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8298     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8301     doc.ClearSelection2 True
8302     StartSketch "XY", Nothing, 0.0#
8303     p = LocalPoint(0.0#, 0.0#, 0.0#)
8304     q = LocalPoint(0.1#, 0.06#, 0.0#)
8305     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8306     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8308     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8309     EndEntity
8310     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8311     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8312     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8316     doc.SketchManager.InsertSketch True
8317     Set feature = NewestFeature()
8318     Remember "0", feature
8319     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8322     doc.ClearSelection2 True
8323     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8324     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8332     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
8336     StartSketch "XY", Nothing, 0.0#
8337     p = LocalPoint(0.0#, 0.0#, 0.0#)
8338     q = LocalPoint(0.1#, 0.06#, 0.0#)
8339     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8340     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8342     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8343     EndEntity
8344     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8345     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8346     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8348     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8350     doc.SketchManager.InsertSketch True
8351     Set feature = NewestFeature()
8352     Remember "0", feature
8353     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8356     doc.ClearSelection2 True
8357     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8358     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8367     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8370     doc.ClearSelection2 True
8371     StartSketch "XY", Nothing, 0.0#
8372     p = LocalPoint(0.0#, 0.0#, 0.0#)
8373     q = LocalPoint(0.1#, 0.06#, 0.0#)
8374     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8375     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8377     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8378     EndEntity
8379     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8380     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8381     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8383     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8385     doc.SketchManager.InsertSketch True
8386     Set feature = NewestFeature()
8387     Remember "0", feature
8388     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8391     doc.ClearSelection2 True
8392     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8393     Remember "1", feature
8394     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8397     doc.ClearSelection2 True
8398     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8399     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8400     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8409     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8412     doc.ClearSelection2 True
8413     StartSketch "XY", Nothing, 0.0#
8414     p = LocalPoint(0.0#, 0.0#, 0.0#)
8415     q = LocalPoint(0.1#, 0.06#, 0.0#)
8416     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8417     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8419     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8420     EndEntity
8421     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8422     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8423     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8425     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8427     doc.SketchManager.InsertSketch True
8428     Set feature = NewestFeature()
8429     Remember "0", feature
8430     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8433     doc.ClearSelection2 True
8434     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8435     Remember "1", feature
8436     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8439     doc.ClearSelection2 True
8440     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8441     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8442     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8451     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8454     doc.ClearSelection2 True
8455     StartSketch "XY", Nothing, 0.0#
8456     p = LocalPoint(0.0#, 0.0#, 0.0#)
8457     q = LocalPoint(0.1#, 0.06#, 0.0#)
8458     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8459     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8461     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8462     EndEntity
8463     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8464     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8465     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8467     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8469     doc.SketchManager.InsertSketch True
8470     Set feature = NewestFeature()
8471     Remember "0", feature
8472     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8475     doc.ClearSelection2 True
8476     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8477     Remember "1", feature
8478     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8481     doc.ClearSelection2 True
8482     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8483     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8484     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8493     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8496     doc.ClearSelection2 True
8497     StartSketch "XY", Nothing, 0.0#
8498     p = LocalPoint(0.0#, 0.0#, 0.0#)
8499     q = LocalPoint(0.1#, 0.06#, 0.0#)
8500     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8501     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8503     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8504     EndEntity
8505     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8506     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8507     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8509     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8511     doc.SketchManager.InsertSketch True
8512     Set feature = NewestFeature()
8513     Remember "0", feature
8514     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8517     doc.ClearSelection2 True
8518     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8519     Remember "1", feature
8520     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8523     doc.ClearSelection2 True
8524     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8525     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8526     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8535     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8538     doc.ClearSelection2 True
8539     StartSketch "XY", Nothing, 0.0#
8540     p = LocalPoint(0.0#, 0.0#, 0.0#)
8541     q = LocalPoint(0.1#, 0.06#, 0.0#)
8542     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8543     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8545     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8546     EndEntity
8547     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8548     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8549     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8551     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8553     doc.SketchManager.InsertSketch True
8554     Set feature = NewestFeature()
8555     Remember "0", feature
8556     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8559     doc.ClearSelection2 True
8560     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8561     Remember "1", feature
8562     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8565     doc.ClearSelection2 True
8566     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8567     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8568     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8578     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8581     doc.ClearSelection2 True
8582     StartSketch "XY", Nothing, 0.0#
8583     p = LocalPoint(0.0#, 0.0#, 0.0#)
8584     q = LocalPoint(0.1#, 0.06#, 0.0#)
8585     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8586     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8588     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8589     EndEntity
8590     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8591     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8592     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8594     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8596     doc.SketchManager.InsertSketch True
8597     Set feature = NewestFeature()
8598     Remember "0", feature
8599     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8602     doc.ClearSelection2 True
8603     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8604     Remember "1", feature
8605     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8608     doc.ClearSelection2 True
8609     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8610     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8611     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8612     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8622     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8625     doc.ClearSelection2 True
8626     StartSketch "XY", Nothing, 0.0#
8627     p = LocalPoint(0.0#, 0.0#, 0.0#)
8628     q = LocalPoint(0.1#, 0.06#, 0.0#)
8629     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8630     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8632     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8633     EndEntity
8634     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8635     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8636     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8638     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8640     doc.SketchManager.InsertSketch True
8641     Set feature = NewestFeature()
8642     Remember "0", feature
8643     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8646     doc.ClearSelection2 True
8647     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8648     Remember "1", feature
8649     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8652     doc.ClearSelection2 True
8653     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8654     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8655     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8656     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8665     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8668     doc.ClearSelection2 True
8669     StartSketch "XY", Nothing, 0.0#
8670     p = LocalPoint(0.0#, 0.0#, 0.0#)
8671     q = LocalPoint(0.1#, 0.06#, 0.0#)
8672     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8673     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8675     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8676     EndEntity
8677     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8678     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8679     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8681     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8683     doc.SketchManager.InsertSketch True
8684     Set feature = NewestFeature()
8685     Remember "0", feature
8686     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8689     doc.ClearSelection2 True
8690     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8691     Remember "1", feature
8692     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8695     doc.ClearSelection2 True
8696     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8697     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8698     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8711     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8714     doc.ClearSelection2 True
8715     StartSketch "XY", Nothing, 0.0#
8716     p = LocalPoint(0.0#, 0.0#, 0.0#)
8717     q = LocalPoint(0.1#, 0.06#, 0.0#)
8718     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8719     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8721     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8722     EndEntity
8723     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8724     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8725     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8727     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8729     doc.SketchManager.InsertSketch True
8730     Set feature = NewestFeature()
8731     Remember "0", feature
8732     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8733     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8735     doc.ClearSelection2 True
8736     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8737     Remember "1", feature
8738     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8741     doc.ClearSelection2 True
8742     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8743     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8744     Set flangeEdges(0) = segment
8745     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8746     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8747     Set flangeEdges(1) = segment
8748     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8749     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8750     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8751     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8760     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8763     doc.ClearSelection2 True
8764     StartSketch "XY", Nothing, 0.0#
8765     p = LocalPoint(0.0#, 0.0#, 0.0#)
8766     q = LocalPoint(0.1#, 0.06#, 0.0#)
8767     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8768     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8770     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8771     EndEntity
8772     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8773     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8774     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8776     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8778     doc.SketchManager.InsertSketch True
8779     Set feature = NewestFeature()
8780     Remember "0", feature
8781     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8784     doc.ClearSelection2 True
8785     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8786     Remember "1", feature
8787     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8790     doc.ClearSelection2 True
8791     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8792     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8793     Set flangeEdges(0) = segment
8794     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8795     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8796     Set flangeEdges(1) = segment
8797     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8798     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8799     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8800     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8809     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8812     doc.ClearSelection2 True
8813     StartSketch "XY", Nothing, 0.0#
8814     p = LocalPoint(0.0#, 0.0#, 0.0#)
8815     q = LocalPoint(0.1#, 0.06#, 0.0#)
8816     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8817     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8819     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8820     EndEntity
8821     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8822     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8823     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8827     doc.SketchManager.InsertSketch True
8828     Set feature = NewestFeature()
8829     Remember "0", feature
8830     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8833     doc.ClearSelection2 True
8834     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8835     Remember "1", feature
8836     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8839     doc.ClearSelection2 True
8840     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8841     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8842     Set flangeEdges(0) = segment
8843     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8844     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8845     Set flangeEdges(1) = segment
8846     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8847     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8848     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8849     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8858     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8861     doc.ClearSelection2 True
8862     StartSketch "XY", Nothing, 0.0#
8863     p = LocalPoint(0.0#, 0.0#, 0.0#)
8864     q = LocalPoint(0.1#, 0.06#, 0.0#)
8865     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8866     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8868     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8869     EndEntity
8870     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8871     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8872     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8874     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8876     doc.SketchManager.InsertSketch True
8877     Set feature = NewestFeature()
8878     Remember "0", feature
8879     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8882     doc.ClearSelection2 True
8883     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8884     Remember "1", feature
8885     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8890     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8891     Set flangeEdges(0) = segment
8892     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8893     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8894     Set flangeEdges(1) = segment
8895     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8896     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8897     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8898     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8907     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8910     doc.ClearSelection2 True
8911     StartSketch "XY", Nothing, 0.0#
8912     p = LocalPoint(0.0#, 0.0#, 0.0#)
8913     q = LocalPoint(0.1#, 0.06#, 0.0#)
8914     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8915     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8917     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8918     EndEntity
8919     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8920     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8921     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8923     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8925     doc.SketchManager.InsertSketch True
8926     Set feature = NewestFeature()
8927     Remember "0", feature
8928     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8931     doc.ClearSelection2 True
8932     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8933     Remember "1", feature
8934     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8937     doc.ClearSelection2 True
8938     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8939     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8940     Set flangeEdges(0) = segment
8941     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8942     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8943     Set flangeEdges(1) = segment
8944     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8945     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8946     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8947     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8956     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8959     doc.ClearSelection2 True
8960     StartSketch "XY", Nothing, 0.0#
8961     p = LocalPoint(0.0#, 0.0#, 0.0#)
8962     q = LocalPoint(0.1#, 0.06#, 0.0#)
8963     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8964     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8966     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8967     EndEntity
8968     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8969     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8970     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8972     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8974     doc.SketchManager.InsertSketch True
8975     Set feature = NewestFeature()
8976     Remember "0", feature
8977     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8980     doc.ClearSelection2 True
8981     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8982     Remember "1", feature
8983     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8986     doc.ClearSelection2 True
8987     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8988     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8989     Set flangeEdges(0) = segment
8990     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8991     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8992     Set flangeEdges(1) = segment
8993     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8994     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8995     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8996     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9005     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9008     doc.ClearSelection2 True
9009     StartSketch "XY", Nothing, 0.0#
9010     p = LocalPoint(0.0#, 0.0#, 0.0#)
9011     q = LocalPoint(0.1#, 0.06#, 0.0#)
9012     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9013     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9015     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9016     EndEntity
9017     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9018     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9019     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9021     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9023     doc.SketchManager.InsertSketch True
9024     Set feature = NewestFeature()
9025     Remember "0", feature
9026     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9029     doc.ClearSelection2 True
9030     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9031     Remember "1", feature
9032     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9037     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9038     Remember "2", feature
9039     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9042     doc.ClearSelection2 True
9043     p = Array(0.05#, 0.06#, 0.022#)
9044     p(2) = FlangeTop(p(2), 2, 1)
9045     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9046     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9055     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9058     doc.ClearSelection2 True
9059     StartSketch "XY", Nothing, 0.0#
9060     p = LocalPoint(0.0#, 0.0#, 0.0#)
9061     q = LocalPoint(0.1#, 0.06#, 0.0#)
9062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9063     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9065     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9066     EndEntity
9067     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9068     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9069     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9071     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9073     doc.SketchManager.InsertSketch True
9074     Set feature = NewestFeature()
9075     Remember "0", feature
9076     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9079     doc.ClearSelection2 True
9080     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9081     Remember "1", feature
9082     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9085     doc.ClearSelection2 True
9086     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9087     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9088     Remember "2", feature
9089     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9090     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9092     doc.ClearSelection2 True
9093     p = Array(0.05#, 0.06#, 0.022#)
9094     p(2) = FlangeTop(p(2), 2, 1)
9095     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9096     Remember "3", feature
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
9117     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9120     doc.ClearSelection2 True
9121     StartSketch "XY", Nothing, 0.0#
9122     p = LocalPoint(0.0#, 0.0#, 0.0#)
9123     q = LocalPoint(0.1#, 0.06#, 0.0#)
9124     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9125     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9127     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9128     EndEntity
9129     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9130     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9131     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9133     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9135     doc.SketchManager.InsertSketch True
9136     Set feature = NewestFeature()
9137     Remember "0", feature
9138     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9141     doc.ClearSelection2 True
9142     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9143     Remember "1", feature
9144     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9147     doc.ClearSelection2 True
9148     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9149     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9150     Remember "2", feature
9151     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9154     doc.ClearSelection2 True
9155     p = Array(0.05#, 0.06#, 0.022#)
9156     p(2) = FlangeTop(p(2), 2, 1)
9157     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9158     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9167     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9170     doc.ClearSelection2 True
9171     StartSketch "XY", Nothing, 0.0#
9172     p = LocalPoint(0.0#, 0.0#, 0.0#)
9173     q = LocalPoint(0.1#, 0.06#, 0.0#)
9174     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9175     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9177     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9178     EndEntity
9179     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9180     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9181     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9183     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9185     doc.SketchManager.InsertSketch True
9186     Set feature = NewestFeature()
9187     Remember "0", feature
9188     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9191     doc.ClearSelection2 True
9192     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9193     Remember "1", feature
9194     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9197     doc.ClearSelection2 True
9198     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9199     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9200     Remember "2", feature
9201     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9204     doc.ClearSelection2 True
9205     p = Array(0.05#, 0.06#, 0.022#)
9206     p(2) = FlangeTop(p(2), 2, 1)
9207     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9208     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9217     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9220     doc.ClearSelection2 True
9221     StartSketch "XY", Nothing, 0.0#
9222     p = LocalPoint(0.0#, 0.0#, 0.0#)
9223     q = LocalPoint(0.1#, 0.06#, 0.0#)
9224     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9225     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9227     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9228     EndEntity
9229     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9230     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9231     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9233     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9235     doc.SketchManager.InsertSketch True
9236     Set feature = NewestFeature()
9237     Remember "0", feature
9238     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9241     doc.ClearSelection2 True
9242     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9243     Remember "1", feature
9244     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9247     doc.ClearSelection2 True
9248     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9249     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9250     Set flangeEdges(0) = segment
9251     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9252     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9253     Set flangeEdges(1) = segment
9254     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9255     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
9256     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9257     Remember "2", feature
9258     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9261     doc.ClearSelection2 True
9262     Set feature = FoldedFlatPattern()
9263     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9272     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9275     doc.ClearSelection2 True
9276     StartSketch "XY", Nothing, 0.0#
9277     p = LocalPoint(0.0#, 0.0#, 0.0#)
9278     q = LocalPoint(0.1#, 0.06#, 0.0#)
9279     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9280     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9282     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9283     EndEntity
9284     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9285     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9286     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9288     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9290     doc.SketchManager.InsertSketch True
9291     Set feature = NewestFeature()
9292     Remember "0", feature
9293     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9296     doc.ClearSelection2 True
9297     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9298     Remember "1", feature
9299     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9302     doc.ClearSelection2 True
9303     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9304     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
9305     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9314     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9317     doc.ClearSelection2 True
9318     StartSketch "XY", Nothing, 0.0#
9319     p = LocalPoint(0.0#, 0.0#, 0.0#)
9320     q = LocalPoint(0.1#, 0.06#, 0.0#)
9321     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9322     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9324     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9325     EndEntity
9326     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9327     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9328     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9330     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9332     doc.SketchManager.InsertSketch True
9333     Set feature = NewestFeature()
9334     Remember "0", feature
9335     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9338     doc.ClearSelection2 True
9339     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9340     Remember "1", feature
9341     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9344     doc.ClearSelection2 True
9345     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9346     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9347     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9356     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9359     doc.ClearSelection2 True
9360     StartSketch "XY", Nothing, 0.0#
9361     p = LocalPoint(0.0#, 0.0#, 0.0#)
9362     q = LocalPoint(0.1#, 0.06#, 0.0#)
9363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9364     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9366     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9367     EndEntity
9368     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9369     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9370     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9372     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9374     doc.SketchManager.InsertSketch True
9375     Set feature = NewestFeature()
9376     Remember "0", feature
9377     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9380     doc.ClearSelection2 True
9381     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9382     Remember "1", feature
9383     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9386     doc.ClearSelection2 True
9387     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9388     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9389     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9398     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9401     doc.ClearSelection2 True
9402     StartSketch "XY", Nothing, 0.0#
9403     p = LocalPoint(0.0#, 0.0#, 0.0#)
9404     q = LocalPoint(0.1#, 0.06#, 0.0#)
9405     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9425     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9428     doc.ClearSelection2 True
9429     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9430     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9431     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9439     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9442     doc.ClearSelection2 True
9443     StartSketch "XY", Nothing, 0.0#
9444     p = LocalPoint(0.0#, 0.0#, 0.0#)
9445     q = LocalPoint(0.1#, 0.06#, 0.0#)
9446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9466     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9469     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9471     doc.ClearSelection2 True
9472     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9473     Set feature = BreakCornerFeature(0.003#)
9474     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
9489     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9509     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9512     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9514     doc.ClearSelection2 True
9515     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9516     Set feature = BreakCornerFeature(0.005#)
9517     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9525     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9528     doc.ClearSelection2 True
9529     StartSketch "XY", Nothing, 0.0#
9530     p = LocalPoint(0.0#, 0.0#, 0.0#)
9531     q = LocalPoint(0.1#, 0.06#, 0.0#)
9532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9533     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9535     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9536     EndEntity
9537     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9538     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9539     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9541     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9543     doc.SketchManager.InsertSketch True
9544     Set feature = NewestFeature()
9545     Remember "0", feature
9546     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9549     doc.ClearSelection2 True
9550     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9551     Remember "1", feature
9552     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9555     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9557     doc.ClearSelection2 True
9558     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9559     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9560     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9561     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9562     Set feature = BreakCornerFeature(0.003#)
9563     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9572     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9575     doc.ClearSelection2 True
9576     StartSketch "XY", Nothing, 0.0#
9577     p = LocalPoint(0.0#, 0.0#, 0.0#)
9578     q = LocalPoint(0.1#, 0.06#, 0.0#)
9579     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9580     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9582     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9583     EndEntity
9584     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9585     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9586     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9588     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9590     doc.SketchManager.InsertSketch True
9591     Set feature = NewestFeature()
9592     Remember "0", feature
9593     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9596     doc.ClearSelection2 True
9597     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9598     Remember "1", feature
9599     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9602     doc.ClearSelection2 True
9603     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9604     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9606     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9607     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9618     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9621     doc.ClearSelection2 True
9622     StartSketch "XY", Nothing, 0.0#
9623     p = LocalPoint(0.0#, 0.0#, 0.0#)
9624     q = LocalPoint(0.1#, 0.06#, 0.0#)
9625     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9626     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9628     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9629     EndEntity
9630     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9631     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9632     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9636     doc.SketchManager.InsertSketch True
9637     Set feature = NewestFeature()
9638     Remember "0", feature
9639     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9642     doc.ClearSelection2 True
9643     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9644     Remember "1", feature
9645     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9648     doc.ClearSelection2 True
9649     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9650     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9652     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9653     Remember "hole", feature
9654     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9657     doc.ClearSelection2 True
9658     Set axis1 = WorldAxis(1, 0, 0)
9659     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9661     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9663     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9665     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9666     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9668     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9670     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9671     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9682     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9685     doc.ClearSelection2 True
9686     StartSketch "XY", Nothing, 0.0#
9687     p = LocalPoint(0.0#, 0.0#, 0.0#)
9688     q = LocalPoint(0.1#, 0.06#, 0.0#)
9689     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9690     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9692     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9693     EndEntity
9694     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9695     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9696     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9698     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9700     doc.SketchManager.InsertSketch True
9701     Set feature = NewestFeature()
9702     Remember "0", feature
9703     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9706     doc.ClearSelection2 True
9707     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9708     Remember "1", feature
9709     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9712     doc.ClearSelection2 True
9713     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9714     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9716     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9717     Remember "hole", feature
9718     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9721     doc.ClearSelection2 True
9722     Set axis1 = WorldAxis(1, 0, 0)
9723     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9725     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9727     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9729     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9730     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9732     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9734     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9735     Remember "pattern", feature
9736     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9739     doc.ClearSelection2 True
9740     Set feature = ReferencePlane("YZ", 0.05#)
9741     Remember "4", feature
9742     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9745     doc.ClearSelection2 True
9746     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9748     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9750     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9751     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9753     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9754     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9756     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9758     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9759     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9770     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9773     doc.ClearSelection2 True
9774     StartSketch "XY", Nothing, 0.0#
9775     p = LocalPoint(0.0#, 0.0#, 0.0#)
9776     q = LocalPoint(0.1#, 0.06#, 0.0#)
9777     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9778     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9780     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9781     EndEntity
9782     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9783     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9784     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9786     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9788     doc.SketchManager.InsertSketch True
9789     Set feature = NewestFeature()
9790     Remember "0", feature
9791     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9794     doc.ClearSelection2 True
9795     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9796     Remember "1", feature
9797     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9800     doc.ClearSelection2 True
9801     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9802     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9804     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9805     Remember "hole", feature
9806     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9809     doc.ClearSelection2 True
9810     Set axis1 = WorldAxis(1, 0, 0)
9811     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9815     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9817     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9818     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9820     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9822     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9823     Remember "pattern", feature
9824     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9827     doc.ClearSelection2 True
9828     Set feature = ReferencePlane("YZ", 0.05#)
9829     Remember "4", feature
9830     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9833     doc.ClearSelection2 True
9834     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9836     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9838     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9839     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9841     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9842     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9844     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9846     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9847     Remember "5", feature
9848     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9851     doc.ClearSelection2 True
9852     Set feature = FoldedFlatPattern()
9853     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9859     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9862     doc.ClearSelection2 True
9863     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9864     Set feature = InsertComponent("P01a", "block", transform, True)
9865     Remember "0", feature
9866     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9869     doc.ClearSelection2 True
9870     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9871     Set feature = InsertComponent("P02a", "ring", transform, False)
9872     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9878     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9881     doc.ClearSelection2 True
9882     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9883     Set feature = InsertComponent("P01a", "block", transform, True)
9884     Remember "0", feature
9885     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9888     doc.ClearSelection2 True
9889     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9890     Set feature = InsertComponent("P02a", "ring", transform, False)
9891     Remember "1", feature
9892     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9895     doc.ClearSelection2 True
9896     Set feature = components("block")
9897     Ground feature, False
9898     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9904     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9907     doc.ClearSelection2 True
9908     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9909     Set feature = InsertComponent("P01a", "block", transform, True)
9910     Remember "0", feature
9911     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9914     doc.ClearSelection2 True
9915     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9916     Set feature = InsertComponent("P02a", "ring", transform, False)
9917     Remember "1", feature
9918     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9921     doc.ClearSelection2 True
9922     Set feature = components("ring")
9923     Ground feature, True
9924     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9930     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9933     doc.ClearSelection2 True
9934     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9935     Set feature = InsertComponent("P01a", "block", transform, True)
9936     Remember "0", feature
9937     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9940     doc.ClearSelection2 True
9941     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9942     Set feature = InsertComponent("P02a", "ring", transform, False)
9943     Remember "1", feature
9944     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9947     doc.ClearSelection2 True
9948     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9950     feature.Visible = 0
9951     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9957     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9960     doc.ClearSelection2 True
9961     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9962     Set feature = InsertComponent("P01a", "block", transform, True)
9963     Remember "0", feature
9964     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9967     doc.ClearSelection2 True
9968     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9969     Set feature = InsertComponent("P02a", "ring", transform, False)
9970     Remember "1", feature
9971     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9974     doc.ClearSelection2 True
9975     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9977     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9978     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9984     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9987     doc.ClearSelection2 True
9988     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9989     Set feature = InsertComponent("P01a", "block", transform, True)
9990     Remember "0", feature
9991     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9994     doc.ClearSelection2 True
9995     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9996     Set feature = InsertComponent("P02a", "ring", transform, False)
9997     Remember "1", feature
9998     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10001     doc.ClearSelection2 True
10002     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10004     doc.ClearSelection2 True
10005     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10006     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10007     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10008     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10014     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10017     doc.ClearSelection2 True
10018     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10019     Set feature = InsertComponent("P01a", "block", transform, True)
10020     Remember "0", feature
10021     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10024     doc.ClearSelection2 True
10025     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10026     Set feature = InsertComponent("P02a", "ring", transform, False)
10027     Remember "1", feature
10028     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10031     doc.ClearSelection2 True
10032     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10034     doc.ClearSelection2 True
10035     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10036     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10037     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10038     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10044     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10047     doc.ClearSelection2 True
10048     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10049     Set feature = InsertComponent("P01a", "block", transform, True)
10050     Remember "0", feature
10051     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10054     doc.ClearSelection2 True
10055     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10056     Set feature = InsertComponent("P02a", "ring", transform, False)
10057     Remember "1", feature
10058     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10061     doc.ClearSelection2 True
10062     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10064     doc.ClearSelection2 True
10065     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10066     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10067     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10068     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10074     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10077     doc.ClearSelection2 True
10078     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10079     Set feature = InsertComponent("P01a", "block", transform, True)
10080     Remember "0", feature
10081     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10084     doc.ClearSelection2 True
10085     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10086     Set feature = InsertComponent("P02a", "ring", transform, False)
10087     Remember "1", feature
10088     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10091     doc.ClearSelection2 True
10092     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10094     doc.ClearSelection2 True
10095     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10096     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10097     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10098     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10104     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10107     doc.ClearSelection2 True
10108     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10109     Set feature = InsertComponent("P01a", "block", transform, True)
10110     Remember "0", feature
10111     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10114     doc.ClearSelection2 True
10115     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10116     Set feature = InsertComponent("P02a", "ring", transform, False)
10117     Remember "1", feature
10118     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10121     doc.ClearSelection2 True
10122     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10124     doc.ClearSelection2 True
10125     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10126     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10127     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10128     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10134     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10137     doc.ClearSelection2 True
10138     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10139     Set feature = InsertComponent("P01a", "block", transform, True)
10140     Remember "0", feature
10141     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10144     doc.ClearSelection2 True
10145     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10146     Set feature = InsertComponent("P02a", "ring", transform, False)
10147     Remember "1", feature
10148     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10151     doc.ClearSelection2 True
10152     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10154     doc.ClearSelection2 True
10155     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10156     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10157     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10158     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10164     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10167     doc.ClearSelection2 True
10168     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10169     Set feature = InsertComponent("P03a", "P03a", transform, True)
10170     Remember "0", feature
10171     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10174     doc.ClearSelection2 True
10175     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10176     Set feature = InsertComponent("P16a", "P16a", transform, False)
10177     Remember "1", feature
10178     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10181     doc.ClearSelection2 True
10182     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10184     doc.ClearSelection2 True
10185     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10186     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10187     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10188     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10190     doc.ClearSelection2 True
10191     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10192     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10193     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10194     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10200     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10203     doc.ClearSelection2 True
10204     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10205     Set feature = InsertComponent("P03a", "P03a", transform, True)
10206     Remember "0", feature
10207     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10210     doc.ClearSelection2 True
10211     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10212     Set feature = InsertComponent("P16a", "P16a", transform, False)
10213     Remember "1", feature
10214     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10217     doc.ClearSelection2 True
10218     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10220     doc.ClearSelection2 True
10221     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10222     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10223     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10224     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10226     doc.ClearSelection2 True
10227     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10228     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10229     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10230     Remember "2", feature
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
10242     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10245     doc.ClearSelection2 True
10246     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10247     Set feature = InsertComponent("P01a", "P01a", transform, True)
10248     Remember "0", feature
10249     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10252     doc.ClearSelection2 True
10253     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10254     Set feature = InsertComponent("P16a", "P16a", transform, False)
10255     Remember "1", feature
10256     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10259     doc.ClearSelection2 True
10260     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10261     tangentTry = 0
10262     tangentAlign = 1
10263     tangentLog = ""
10264     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10266         doc.ClearSelection2 True
10267         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10268         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10269         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10270         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10271         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10272         If tangentOk Then Exit Do
10273         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10274         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10276         doc.EditUndo2 1
10277         tangentAlign = 1 - tangentAlign
10278         tangentTry = tangentTry + 1
    Loop
10280     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10281     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10282     Remember "2", feature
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
10294     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10297     doc.ClearSelection2 True
10298     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10299     Set feature = InsertComponent("P01a", "P01a", transform, True)
10300     Remember "0", feature
10301     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10304     doc.ClearSelection2 True
10305     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10306     Set feature = InsertComponent("P16a", "P16a", transform, False)
10307     Remember "1", feature
10308     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10311     doc.ClearSelection2 True
10312     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10313     tangentTry = 0
10314     tangentAlign = 0
10315     tangentLog = ""
10316     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10318         doc.ClearSelection2 True
10319         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10320         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10321         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10322         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10323         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10324         If tangentOk Then Exit Do
10325         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10326         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10328         doc.EditUndo2 1
10329         tangentAlign = 1 - tangentAlign
10330         tangentTry = tangentTry + 1
    Loop
10332     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10333     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10334     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10343     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10346     doc.ClearSelection2 True
10347     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10348     Set feature = InsertComponent("P01a", "block", transform, True)
10349     Remember "0", feature
10350     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10353     doc.ClearSelection2 True
10354     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10355     Set feature = InsertComponent("P02a", "ring", transform, False)
10356     Remember "1", feature
10357     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10360     doc.ClearSelection2 True
10361     Set axis1 = WorldAxis(1, 0, 0)
10362     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10364     doc.ClearSelection2 True
10365     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10367     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10369     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10371     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10373     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10375     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10377     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10378     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10387     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10390     doc.ClearSelection2 True
10391     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10392     Set feature = InsertComponent("P01a", "block", transform, True)
10393     Remember "0", feature
10394     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10397     doc.ClearSelection2 True
10398     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10399     Set feature = InsertComponent("P02a", "ring", transform, False)
10400     Remember "1", feature
10401     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10404     doc.ClearSelection2 True
10405     Set axis1 = WorldAxis(1, 0, 0)
10406     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10408     doc.ClearSelection2 True
10409     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10411     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10413     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10415     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10417     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10419     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10421     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10422     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10428     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10431     doc.ClearSelection2 True
10432     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10433     Set feature = InsertComponent("P01a", "block", transform, True)
10434     Remember "0", feature
10435     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10438     doc.ClearSelection2 True
10439     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10440     Set feature = InsertComponent("P02a", "ring", transform, False)
10441     Remember "1", feature
10442     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10445     doc.ClearSelection2 True
10446     AddConfigurationState "second", Array("ring"), "master"
10447     Set feature = lastFeature
10448     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10454     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10457     doc.ClearSelection2 True
10458     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10459     Set feature = InsertComponent("P01a", "block", transform, True)
10460     Remember "0", feature
10461     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10464     doc.ClearSelection2 True
10465     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10466     Set feature = InsertComponent("P02a", "ring", transform, False)
10467     Remember "1", feature
10468     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10471     doc.ClearSelection2 True
10472     AddConfigurationState "second", Array("ring"), "second"
10473     Set feature = lastFeature
10474     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10480     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10483     doc.ClearSelection2 True
10484     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10485     Set feature = InsertComponent("P01a", "block", transform, True)
10486     Remember "0", feature
10487     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10490     doc.ClearSelection2 True
10491     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10492     Set feature = InsertComponent("P02a", "ring", transform, False)
10493     Remember "1", feature
10494     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10497     doc.ClearSelection2 True
10498     AddDisplayStateState "View1", Array("ring"), "Default"
10499     Set feature = lastFeature
10500     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10506     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10509     doc.ClearSelection2 True
10510     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10511     Set feature = InsertComponent("P01a", "block", transform, True)
10512     Remember "0", feature
10513     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10516     doc.ClearSelection2 True
10517     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10518     Set feature = InsertComponent("P02a", "ring", transform, False)
10519     Remember "1", feature
10520     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10523     doc.ClearSelection2 True
10524     AddDisplayStateState "View1", Array("ring"), "View1"
10525     Set feature = lastFeature
10526     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10533     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10536     doc.ClearSelection2 True
10537     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10538     Set feature = InsertComponent("P01a", "block", transform, True)
10539     Remember "0", feature
10540     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10543     doc.ClearSelection2 True
10544     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10545     Set feature = InsertComponent("P02a", "ring", transform, False)
10546     Remember "1", feature
10547     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10550     doc.ClearSelection2 True
10551     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10553     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10555     doc.GraphicsRedraw2
10556     Set feature = lastFeature
10557     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10564     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10567     doc.ClearSelection2 True
10568     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10569     Set feature = InsertComponent("P01a", "block", transform, True)
10570     Remember "0", feature
10571     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10574     doc.ClearSelection2 True
10575     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10576     Set feature = InsertComponent("P02a", "ring", transform, False)
10577     Remember "1", feature
10578     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10581     doc.ClearSelection2 True
10582     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10584     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10586     doc.GraphicsRedraw2
10587     Set feature = lastFeature
10588     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10595     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10598     doc.ClearSelection2 True
10599     StartSketch "XZ", Nothing, 0.0#
10600     p = LocalPoint(0.0#, 0.0#, 0.0#)
10601     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10602     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10604     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10605     EndEntity
10606     Require segment, "Sketch entity creation failed"
10607     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10609     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10611     doc.SketchManager.InsertSketch True
10612     Set feature = NewestFeature()
10613     Remember "axis_circle", feature
10614     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10617     doc.ClearSelection2 True
10618     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10619     Remember "curve", feature
10620     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10623     doc.ClearSelection2 True
10624     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10625     Remember "profile_plane", feature
10626     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10629     doc.ClearSelection2 True
10630     StartSketchOnFeature Ref("profile_plane")
10631     VerifyProfilePlane
10632     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10633     ProfileCentre p
10634     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10635     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10637     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10638     EndEntity
10639     Require segment, "Sketch entity creation failed"
10640     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10641     PierceCircle segment, Ref("curve")
10642     profileCircleRadius = 0.001#
10643     DiagCircleCentre segment
10644     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10646     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10648     doc.SketchManager.InsertSketch True
10649     Set feature = NewestFeature()
10650     Remember "profile", feature
10651     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10654     doc.ClearSelection2 True
10655     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10656     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10663     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10666     doc.ClearSelection2 True
10667     StartSketch "XZ", Nothing, 0.0#
10668     p = LocalPoint(0.0#, 0.0#, 0.0#)
10669     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10670     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10672     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10673     EndEntity
10674     Require segment, "Sketch entity creation failed"
10675     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10677     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10679     doc.SketchManager.InsertSketch True
10680     Set feature = NewestFeature()
10681     Remember "axis_circle", feature
10682     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10685     doc.ClearSelection2 True
10686     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10687     Remember "curve", feature
10688     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10691     doc.ClearSelection2 True
10692     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10693     Remember "profile_plane", feature
10694     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10697     doc.ClearSelection2 True
10698     StartSketchOnFeature Ref("profile_plane")
10699     VerifyProfilePlane
10700     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10701     ProfileCentre p
10702     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10703     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10705     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10706     EndEntity
10707     Require segment, "Sketch entity creation failed"
10708     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10709     PierceCircle segment, Ref("curve")
10710     profileCircleRadius = 0.001#
10711     DiagCircleCentre segment
10712     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10714     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10716     doc.SketchManager.InsertSketch True
10717     Set feature = NewestFeature()
10718     Remember "profile", feature
10719     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10722     doc.ClearSelection2 True
10723     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10724     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10731     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10734     doc.ClearSelection2 True
10735     StartSketch "XZ", Nothing, 0.0#
10736     p = LocalPoint(0.0#, 0.0#, 0.0#)
10737     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10738     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10740     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10741     EndEntity
10742     Require segment, "Sketch entity creation failed"
10743     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10745     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10747     doc.SketchManager.InsertSketch True
10748     Set feature = NewestFeature()
10749     Remember "axis_circle", feature
10750     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10753     doc.ClearSelection2 True
10754     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10755     Remember "curve", feature
10756     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10759     doc.ClearSelection2 True
10760     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10761     Remember "profile_plane", feature
10762     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10765     doc.ClearSelection2 True
10766     StartSketchOnFeature Ref("profile_plane")
10767     VerifyProfilePlane
10768     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10769     ProfileCentre p
10770     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10771     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10773     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10774     EndEntity
10775     Require segment, "Sketch entity creation failed"
10776     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10777     PierceCircle segment, Ref("curve")
10778     profileCircleRadius = 0.001#
10779     DiagCircleCentre segment
10780     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10782     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10784     doc.SketchManager.InsertSketch True
10785     Set feature = NewestFeature()
10786     Remember "profile", feature
10787     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10790     doc.ClearSelection2 True
10791     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10792     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10799     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10802     doc.ClearSelection2 True
10803     StartSketch "XZ", Nothing, 0.0#
10804     p = LocalPoint(0.0#, 0.0#, 0.0#)
10805     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10806     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10808     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10809     EndEntity
10810     Require segment, "Sketch entity creation failed"
10811     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10815     doc.SketchManager.InsertSketch True
10816     Set feature = NewestFeature()
10817     Remember "axis_circle", feature
10818     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10821     doc.ClearSelection2 True
10822     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10823     Remember "curve", feature
10824     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10827     doc.ClearSelection2 True
10828     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10829     Remember "profile_plane", feature
10830     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10833     doc.ClearSelection2 True
10834     StartSketchOnFeature Ref("profile_plane")
10835     VerifyProfilePlane
10836     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10837     ProfileCentre p
10838     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10839     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10841     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10842     EndEntity
10843     Require segment, "Sketch entity creation failed"
10844     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10845     PierceCircle segment, Ref("curve")
10846     profileCircleRadius = 0.001#
10847     DiagCircleCentre segment
10848     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10850     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10852     doc.SketchManager.InsertSketch True
10853     Set feature = NewestFeature()
10854     Remember "profile", feature
10855     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10858     doc.ClearSelection2 True
10859     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10860     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10867     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10870     doc.ClearSelection2 True
10871     StartSketch "XZ", Nothing, 0.0#
10872     p = LocalPoint(0.0#, 0.0#, 0.0#)
10873     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10874     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10876     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10877     EndEntity
10878     Require segment, "Sketch entity creation failed"
10879     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10881     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10883     doc.SketchManager.InsertSketch True
10884     Set feature = NewestFeature()
10885     Remember "axis_circle", feature
10886     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10889     doc.ClearSelection2 True
10890     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10891     Remember "curve", feature
10892     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10895     doc.ClearSelection2 True
10896     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10897     Remember "profile_plane", feature
10898     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10901     doc.ClearSelection2 True
10902     StartSketchOnFeature Ref("profile_plane")
10903     VerifyProfilePlane
10904     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10905     ProfileCentre p
10906     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10907     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10909     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10910     EndEntity
10911     Require segment, "Sketch entity creation failed"
10912     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10913     PierceCircle segment, Ref("curve")
10914     profileCircleRadius = 0.001#
10915     DiagCircleCentre segment
10916     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10920     doc.SketchManager.InsertSketch True
10921     Set feature = NewestFeature()
10922     Remember "profile", feature
10923     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10926     doc.ClearSelection2 True
10927     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10928     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10935     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10938     doc.ClearSelection2 True
10939     StartSketch "XZ", Nothing, 0.0#
10940     p = LocalPoint(0.0#, 0.0#, 0.0#)
10941     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10942     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10944     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10945     EndEntity
10946     Require segment, "Sketch entity creation failed"
10947     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10949     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10951     doc.SketchManager.InsertSketch True
10952     Set feature = NewestFeature()
10953     Remember "axis_circle", feature
10954     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10957     doc.ClearSelection2 True
10958     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10959     Remember "curve", feature
10960     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10963     doc.ClearSelection2 True
10964     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10965     Remember "profile_plane", feature
10966     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10969     doc.ClearSelection2 True
10970     StartSketchOnFeature Ref("profile_plane")
10971     VerifyProfilePlane
10972     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10973     ProfileCentre p
10974     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10975     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10977     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10978     EndEntity
10979     Require segment, "Sketch entity creation failed"
10980     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10981     PierceCircle segment, Ref("curve")
10982     profileCircleRadius = 0.001#
10983     DiagCircleCentre segment
10984     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10986     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10988     doc.SketchManager.InsertSketch True
10989     Set feature = NewestFeature()
10990     Remember "profile", feature
10991     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10994     doc.ClearSelection2 True
10995     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10996     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11003     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11006     doc.ClearSelection2 True
11007     StartSketch "XZ", Nothing, 0.0#
11008     p = LocalPoint(0.0#, 0.0#, 0.0#)
11009     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11010     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11012     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11013     EndEntity
11014     Require segment, "Sketch entity creation failed"
11015     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11017     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11019     doc.SketchManager.InsertSketch True
11020     Set feature = NewestFeature()
11021     Remember "axis_circle", feature
11022     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
11023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11025     doc.ClearSelection2 True
11026     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
11027     Remember "curve", feature
11028     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11031     doc.ClearSelection2 True
11032     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11033     Remember "profile_plane", feature
11034     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11037     doc.ClearSelection2 True
11038     StartSketchOnFeature Ref("profile_plane")
11039     VerifyProfilePlane
11040     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11041     ProfileCentre p
11042     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11043     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11045     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11046     EndEntity
11047     Require segment, "Sketch entity creation failed"
11048     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11049     PierceCircle segment, Ref("curve")
11050     profileCircleRadius = 0.001#
11051     DiagCircleCentre segment
11052     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11054     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11056     doc.SketchManager.InsertSketch True
11057     Set feature = NewestFeature()
11058     Remember "profile", feature
11059     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11062     doc.ClearSelection2 True
11063     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11064     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11071     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11074     doc.ClearSelection2 True
11075     StartSketch "XZ", Nothing, 0.0#
11076     p = LocalPoint(0.0#, 0.0#, 0.0#)
11077     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11078     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11080     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11081     EndEntity
11082     Require segment, "Sketch entity creation failed"
11083     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11085     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11087     doc.SketchManager.InsertSketch True
11088     Set feature = NewestFeature()
11089     Remember "axis_circle", feature
11090     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11093     doc.ClearSelection2 True
11094     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
11095     Remember "curve", feature
11096     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11099     doc.ClearSelection2 True
11100     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11101     Remember "profile_plane", feature
11102     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11105     doc.ClearSelection2 True
11106     StartSketchOnFeature Ref("profile_plane")
11107     VerifyProfilePlane
11108     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11109     ProfileCentre p
11110     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11111     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11113     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11114     EndEntity
11115     Require segment, "Sketch entity creation failed"
11116     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11117     PierceCircle segment, Ref("curve")
11118     profileCircleRadius = 0.001#
11119     DiagCircleCentre segment
11120     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11122     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11124     doc.SketchManager.InsertSketch True
11125     Set feature = NewestFeature()
11126     Remember "profile", feature
11127     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11130     doc.ClearSelection2 True
11131     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11132     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11144     doc.ClearSelection2 True
11145     StartSketch "XZ", Nothing, 0.0#
11146     p = LocalPoint(0.0#, 0.0#, 0.0#)
11147     q = LocalPoint(0.04#, 0.0#, 0.0#)
11148     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11149     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11151     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11152     EndEntity
11153     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11155     segment.ConstructionGeometry = False
11156     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11157     p = LocalPoint(0.04#, 0.0#, 0.0#)
11158     q = LocalPoint(0.04#, 0.0#, 0.005#)
11159     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11160     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11162     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11163     EndEntity
11164     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11166     segment.ConstructionGeometry = False
11167     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11168     p = LocalPoint(0.04#, 0.0#, 0.005#)
11169     q = LocalPoint(0.005#, 0.0#, 0.005#)
11170     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11171     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11173     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11174     EndEntity
11175     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11177     segment.ConstructionGeometry = False
11178     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11179     p = LocalPoint(0.005#, 0.0#, 0.005#)
11180     q = LocalPoint(0.005#, 0.0#, 0.03#)
11181     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11182     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11184     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11185     EndEntity
11186     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11188     segment.ConstructionGeometry = False
11189     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11190     p = LocalPoint(0.005#, 0.0#, 0.03#)
11191     q = LocalPoint(0.0#, 0.0#, 0.03#)
11192     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11193     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11195     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11196     EndEntity
11197     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11199     segment.ConstructionGeometry = False
11200     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11201     p = LocalPoint(0.0#, 0.0#, 0.03#)
11202     q = LocalPoint(0.0#, 0.0#, 0.0#)
11203     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11204     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11206     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11207     EndEntity
11208     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11210     segment.ConstructionGeometry = False
11211     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11213     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11215     doc.SketchManager.InsertSketch True
11216     Set feature = NewestFeature()
11217     Remember "0", feature
11218     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11221     doc.ClearSelection2 True
11222     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11224     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11226     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11227     Remember "1", feature
11228     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11231     doc.ClearSelection2 True
11232     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11233     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11235     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11236     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
11241     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11244     doc.ClearSelection2 True
11245     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11246     Set feature = doc
11247     Remember "0", feature
End Sub
