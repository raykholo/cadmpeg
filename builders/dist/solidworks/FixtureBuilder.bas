Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.23.4 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.23.4"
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
167     On Error GoTo Fatal
168     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
170     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
172     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
174     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
175         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
176             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
178             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
182     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
183     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
185     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
187     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
188     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
190     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
192     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
193     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
195     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
197     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
198     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
200     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
202     revision = app.RevisionNumber()
203     pieces = Split(revision, ".")
204     swMajor = CLng(pieces(0))
205     version = CStr(CLng(pieces(0)) + 1992)
206     build = "0"
207     If UBound(pieces) > 0 Then
208         build = pieces(1)
209         For i = 2 To UBound(pieces)
210             build = build & "-" & pieces(i)
        Next i
    End If
213     target = OUTPUT_FOLDER
214     Set fs = CreateObject("Scripting.FileSystemObject")
215     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
218         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
220         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
223     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
225     folder = fs.BuildPath(target, root)
226     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
228     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
229         attempt = attempt + 1
230         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
232         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
235     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
237     oldStep = app.GetUserPreferenceIntegerValue(78)
238     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
240     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
241     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
243     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
244     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
245     Set skipBuilt = CreateObject("Scripting.Dictionary")
246     runBuild = build
247     runVersion = version
248     ScanCrashes target, root, folder, version, build
249     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
250         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
252         FindBuilt target, root, version, build
253         ResolveSkips folder
    End If
255     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
257         If skipBuilt.Exists(DesignId(i)) Then
258             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
260             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
263     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
265     Set shellApp = CreateObject("WScript.Shell")
266     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
270     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
271     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
272     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
274     AppendLog folder, "setup", "finish", 0, 0, finishText
275     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
276     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
279     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
280     On Error Resume Next
281     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
282     Resume Cleanup
Cleanup:
284     On Error Resume Next
285     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
287     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
288     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
289     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
291     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
292     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
293     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
295     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
296     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
297     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
299     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
300     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
301     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
303     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
304     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
305     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
306     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
308     If Len(finalMessage) > 0 Then
309         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
313         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
314         Err.Clear
315         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
320     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
325     noun = "recipes"
326     If total = 1 Then noun = "recipe"
327     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
328     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
338     On Error GoTo Failed
339     Set doc = Nothing
340     Set loadedDocs = Nothing
341     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
342     attemptErrorsSaved = False
343     started = Timer
344     identity = DesignId(index)
345     currentIdentity = identity
346     Set mitigations = CreateObject("Scripting.Dictionary")
347     Set primaryFailures = CreateObject("Scripting.Dictionary")
348     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
349     matrixLogged = False
350     drivenCount = 0
351     Set widthDimension = Nothing
352     apiInputs = "": callInputs = ""
353     stepLabel = identity & ": preflight"
354     status = "failed"
355     files = "[]"
356     currentFolder = folder
357     message = Unsupported(index)
358     If Len(message) = 0 Then message = MissingDependency(index, folder)
359     If Len(message) = 0 Then message = VersionGate(index, major)
360     If major < 26 Then message = "needs SolidWorks 2018+"
361     If Len(message) > 0 Then
362         status = "not_scripted"
363         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
366     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
367         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
368         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
369         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
371         AttemptDesign index, folder, True
372         ClearMarker folder
373         status = "ok"
374         files = attemptFiles
    Else
376         RunProbes index, folder, started, status, message, files
    End If
378     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
381     ClearMarker folder
382     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
383     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
384     status = "failed"
385     files = "[]"
386     Resume Finished
Finished:
388     On Error GoTo ReportFailed
389     priorRows = resultRows
390     If Len(priorRows) > 0 Then priorRows = priorRows & ","
391     GoSub PersistRow
392     On Error GoTo CleanupFailed
393     EndEntity
394     If status <> "ok" Then
395         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
397         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
399         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
401         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
403         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
405         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
407     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
409         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
411         app.CloseDoc doc.GetTitle()
    End If
413     Set doc = Nothing
414     If Not loadedDocs Is Nothing Then
415         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
417             app.CloseDoc CStr(title)
        Next title
    End If
420     Set loadedDocs = Nothing
421     On Error GoTo ReportFailed
422     GoSub PersistRow
423     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
424     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
427     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
428     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
429     status = "failed"
430     files = "[]"
431     GoSub PersistRow
432     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
435     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
437     elapsed = Timer - started
438     If elapsed < 0 Then elapsed = elapsed + 86400#
439     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
443     If CandidateCount(index) > 0 And status <> "not_scripted" Then
444         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
446     resultRow = resultRow & "}"
447     resultRows = priorRows & resultRow
448     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
449     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
454     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
456     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
458     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
460     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
462     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
464     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
466     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
472     i = 1
473     Do While i <= Len(row)
474         c = Mid$(row, i, 1)
475         If c = "{" Then
476             depth = depth + 1
        ElseIf c = "}" Then
478             depth = depth - 1
        ElseIf c = Chr$(34) Then
480             token = ""
481             i = i + 1
482             Do While i <= Len(row)
483                 c = Mid$(row, i, 1)
484                 If c = "\" Then
485                     i = i + 1
486                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
488                     Exit Do
                Else
490                     token = token & c
                End If
492                 i = i + 1
            Loop
494             j = i + 1
495             Do While j <= Len(row) And Mid$(row, j, 1) = " "
496                 j = j + 1
            Loop
498             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
499             If isKey And token = key Then
500                 j = j + 1
501                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
502                     j = j + 1
                Loop
504                 If Mid$(row, j, 1) = Chr$(34) Then
505                     j = j + 1
506                     Do While j <= Len(row)
507                         c = Mid$(row, j, 1)
508                         If c = "\" Then
509                             j = j + 1
510                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
512                             Exit Do
                        Else
514                             JsonRowValue = JsonRowValue & c
                        End If
516                         j = j + 1
                    Loop
                End If
519                 Exit Function
            End If
        End If
522         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
530     Set fs = CreateObject("Scripting.FileSystemObject")
531     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
533     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
535         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
537             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
538                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
540                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
541                 depth = 0: inString = False
542                 For i = 1 To Len(text)
543                     c = Mid$(text, i, 1)
544                     If inString Then
545                         If c = "\" Then
546                             i = i + 1
                        ElseIf c = Chr$(34) Then
548                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
551                         inString = True
                    ElseIf c = "{" Then
553                         depth = depth + 1
554                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
556                         depth = depth - 1
557                         If depth = 0 Then
558                             row = Mid$(text, start, i - start + 1)
559                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
561                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
568     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
575     shown = IIf(Len(candidate) > 0, candidate, "-")
576     channel = FreeFile
577     Open folder & "\inprogress.txt" For Output As #channel
578     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
579     Close #channel
580     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
585     On Error Resume Next
586     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
588     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
589     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
598     Set crashedUnits = CreateObject("Scripting.Dictionary")
599     Set fs = CreateObject("Scripting.FileSystemObject")
600     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
602     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
604         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
606             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
608             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
609             found = False
    stepLabel = currentIdentity & ": FileExists"
611             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
613                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
615                 fs.MoveFile markerPath, knownPath
616                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
618                 fresh = False: found = True
            End If
620             If found Then
621                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
622                 channel = FreeFile
623                 Open knownPath For Input As #channel
624                 Do While Not EOF(channel)
625                     Line Input #channel, textLine
626                     fields = Split(textLine, vbTab)
627                     If UBound(fields) >= 1 Then
628                         sameBuild = True
629                         If UBound(fields) >= 3 Then
630                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
632                         If UBound(fields) >= 4 Then
633                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
636                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
637                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
639                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
640                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
642                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
646                 Close #channel
            End If
        End If
    Next sub1
650     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
656     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
658         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
660     If found = 0 Then
661         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
662         Exit Sub
    End If
664     Do
665         changed = False
666         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
668             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
669                 parts = Split(DependencyIds(i), ",")
670                 For k = 0 To UBound(parts)
671                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
673                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
675                         skipBuilt.Remove dependency
676                         rebuilt = rebuilt & " " & dependency
677                         found = found - 1
678                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
684     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
685     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
689     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
694     currentIdentity = identity
695     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
697     If Len(resultRows) > 0 Then resultRows = resultRows & ","
698     resultRows = resultRows & row
699     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
700     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
705     needle = """status"":" & Quote(status) & ",""error"""
706     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
714     identity = currentIdentity
715     BeginUnit folder, identity, probeCandidate
716     matrixLogged = False
717     drivenCount = 0
718     Set widthDimension = Nothing
719     probeNote = ""
720     Set refs = CreateObject("Scripting.Dictionary")
721     Set components = CreateObject("Scripting.Dictionary")
722     Set stateChecks = New Collection
723     Set loadedDocs = New Collection
724     Set lastFeature = Nothing
725     If IsDrawing(index) Then
726         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
728         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
730         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
731         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
732         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
734         loadedDocs.Add model.GetTitle()
    Else
736         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
739     Set doc = app.NewDocument(template, 0, 0#, 0#)
740     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
742     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
744     attemptOldErrors = doc.ShowFeatureErrorDialog
745     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
747     doc.ShowFeatureErrorDialog = False
748     BuildDesign index
749     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
751         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
753     VerifyEquations
754     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
755     Set fs = CreateObject("Scripting.FileSystemObject")
756     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
757     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
758     attemptFiles = "[]"
759     If Not saveResult Then Exit Sub
760     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
762     SaveFile fs.BuildPath(folder, native)
763     If IsDrawing(index) Then
764         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
766         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
768         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
770         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
773     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
775         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
777         app.CloseDoc doc.GetTitle()
778         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
780         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
782     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
788     On Error GoTo Failed
789     helixStartKnown = False
790     helixEndKnown = False
791     AttemptDesign index, folder, saveResult
792     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
795     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
796     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
802     On Error GoTo Failed
803     If doc Is Nothing Then entityModeSaved = False
804     EndEntity
805     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
807         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
809         app.CloseDoc doc.GetTitle()
    End If
811     Set doc = Nothing
812     attemptErrorsSaved = False
813     If Not loadedDocs Is Nothing Then
814         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
816             app.CloseDoc CStr(title)
        Next title
    End If
819     Set loadedDocs = Nothing
820     Exit Sub
Failed:
822     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
823     Set doc = Nothing
824     Set loadedDocs = Nothing
825     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
830     Set fs = CreateObject("Scripting.FileSystemObject")
831     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
833         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
839     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
840     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
841     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
850     count = CandidateCount(index)
851     probesJson = ""
852     probeKept = ""
853     status = "failed"
854     For k = 1 To count
855         itemName = CandidateName(index, k)
856         elapsed = Timer - started
857         If elapsed < 0 Then elapsed = elapsed + 86400#
858         If kept And elapsed > PROBE_SECONDS Then
859             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
860             entry = ProbeEntry(itemName, False, failure, "")
861             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
863             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
864             entry = ProbeEntry(itemName, False, failure, "")
865             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
866             If Len(summary) > 0 Then summary = summary & " | "
867             summary = summary & itemName & ": " & failure
        Else
869             probeCandidate = itemName
870             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
872                 Set mitigations = CreateObject("Scripting.Dictionary")
873                 Set primaryFailures = CreateObject("Scripting.Dictionary")
874                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
876             failure = TryAttempt(index, folder, Not kept)
877             ReleaseAttempt folder
878             ClearMarker folder
879             probeCandidate = ""
880             If Len(failure) = 0 Then
881                 entry = ProbeEntry(itemName, True, "", probeNote)
882                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
883                 If Not kept Then
884                     kept = True
885                     probeKept = Left$(itemName, 60)
886                     files = attemptFiles
887                     Set keptMitigations = mitigations
888                     Set keptPrimary = primaryFailures
889                     Set keptFallback = fallbackSuccesses
                End If
            Else
892                 entry = ProbeEntry(itemName, False, failure, probeNote)
893                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
894                 If Len(summary) > 0 Then summary = summary & " | "
895                 summary = summary & itemName & ": " & failure
896                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
899         If k <= 20 Then
900             If Len(probesJson) > 0 Then probesJson = probesJson & ","
901             probesJson = probesJson & entry
        End If
    Next k
904     If kept Then
905         status = "ok"
906         Set mitigations = keptMitigations
907         Set primaryFailures = keptPrimary
908         Set fallbackSuccesses = keptFallback
    Else
910         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
917     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
918     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
923     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
925     TryTopologySelect = topology.Select4(appendSelection, data)
926     Exit Function
Failed:
928     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
933     If swMajor < 34 And Not always Then Exit Sub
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
1174         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1178             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1179             selected = TryTopologySelect(topology, appendSelection, data)
1180             afterSelect = before
1181             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1183                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1184                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1185                 If Select4Grew(appendSelection, before, afterSelect) Then
1186                     RecordMitigation "select4-false-but-selected", True
1187                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1188                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1193             selected = topology.Select4(appendSelection, data)
        End If
1195         If Not selected Then
1196             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1197             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1199             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1200                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1202             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1210     If appendSelection Then
1211         Select4Grew = (after = before + 1)
    Else
1213         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1222     If Not appendSelection Then Exit Function
1223     RecordMitigation "multiselect2-append-count", True
1224     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1225     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1226     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1227     If after <> before + 1 Then Exit Function
1228     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1229     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1235     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1236     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1237     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1238     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1245     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1247     bodies = PartDocument(doc).GetBodies2(0, False)
1248     If Not IsEmpty(bodies) Then
1249         For Each body In bodies
1250             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1252                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1255                 entities = body.GetEdges()
            End If
1257             If Not IsEmpty(entities) Then
1258                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1260                     closeFlag = entity.GetClosestPointOn(x, y, z)
1261                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1262                     matches = False
1263                     If distance <= 0.0000001 ^ 2 Then
1264                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1266                             normal = entity.Normal
1267                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1270                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1272                             tangent = curve.Evaluate2(closeFlag(3), 1)
1273                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1274                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1277                     If matches Then
1278                         count = count + 1
1279                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1285     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1291     doc.ClearSelection2 True
1292     If Not face Is Nothing Then
1293         sketchPlane = "face"
1294         Pick face, False, 0
    Else
1296         sketchPlane = plane
1297         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1299         Set feature = doc.FirstFeature()
1300         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1302             If feature.GetTypeName2() = "RefPlane" Then
1303                 If count = wanted Then Exit Do
1304                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1307             Set feature = feature.GetNextFeature()
        Loop
1309         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1311         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1312         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1314             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1315             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1317             doc.ClearSelection2 True
1318             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1320             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1324     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1326     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1331     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1333     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1334     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1335     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1337     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1339     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1340     Require active, "Assembly activation failed"
1341     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1343     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1344     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1346     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1347     Set components(itemName) = component
1348     Ground component, grounded
1349     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1354     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1356     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1357     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1359         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1362         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1368     Set assemblyDoc = doc
1369     On Error GoTo Failed
1370     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1372     Set doc = component.GetModelDoc2()
1373     Require doc, "Component model is not loaded"
1374     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1375     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1377     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1378     Require ComponentGeom, "Component entity mapping failed"
1379     Exit Function
Failed:
1381     message = "(line " & CStr(Erl) & "): " & Err.Description
1382     Set doc = assemblyDoc
1383     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1391     If Left$(probeCandidate, 4) <> "face" Then
1392         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1393         Exit Function
    End If
1395     Set assemblyDoc = doc
1396     On Error GoTo Failed
1397     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1399     Set doc = component.GetModelDoc2()
1400     Require doc, "Component model is not loaded"
1401     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1402     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1404     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1406     faces = edge.GetTwoAdjacentFaces2()
1407     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1408     For i = LBound(faces) To UBound(faces)
1409         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1411         normal = face.Normal
1412         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1414         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1415             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1416             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1418                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1419                 Exit For
            End If
        End If
    Next i
1423     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1424     Exit Function
Failed:
1426     message = "(line " & CStr(Erl) & "): " & Err.Description
1427     Set doc = assemblyDoc
1428     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1433     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1437     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1443     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1444     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1448         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1450         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1451         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1452         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1453         upper = 0#
1454         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1456         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1457         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1460     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1461     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1471     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1473     bodies = PartDocument(doc).GetBodies2(0, False)
1474     If Not IsEmpty(bodies) Then
1475         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1477             entities = body.GetFaces()
1478             If Not IsEmpty(entities) Then
1479                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1481                     closeFlag = entity.GetClosestPointOn(x, y, z)
1482                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1484                         Set surface = entity.GetSurface()
1485                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1487                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1489                                 params = surface.CylinderParams
1490                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1491                                 If length > 0 Then
1492                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1493                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1494                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1495                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1496                                     If size > 0.000000001 Then
1497                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1498                                             count = count + 1
1499                                             Set CylinderFace = entity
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
1510     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1515     Set assemblyDoc = doc
1516     On Error GoTo Failed
1517     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1519     Set doc = component.GetModelDoc2()
1520     Require doc, "Component model is not loaded"
1521     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1522     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1524     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1525     Require ComponentCylinderGeom, "Component entity mapping failed"
1526     Exit Function
Failed:
1528     message = "(line " & CStr(Erl) & "): " & Err.Description
1529     Set doc = assemblyDoc
1530     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1539     box = component.GetBox(False, False)
1540     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1541     If nx <> 0 Then
1542         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1544         index = 1: sign = ny: plane = py
    Else
1546         index = 2: sign = nz: plane = pz
    End If
1548     a = sign * (box(index) - plane)
1549     b = sign * (box(index + 3) - plane)
1550     low = a: high = b
1551     If b < a Then
1552         low = b: high = a
    End If
1554     centre = (low + high) / 2
1555     If wantOutside Then
1556         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1558         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1560     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1567     Set surface = entity.GetSurface()
1568     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1570     params = surface.CylinderParams
1571     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1572     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1577     For Each item In values
1578         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1584     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1586     For Each key In components.Keys
1587         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1589         map(CStr(key)) = CStr(component.Name2)
    Next key
1591     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1602     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1603         RecordMitigation "showconfiguration-already-active", False, True
1604         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1607     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1609     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1610     If nowActive = configName Then
1611         If Not shown Then
1612             RecordMitigation "showconfiguration-false-but-active", True, True
1613             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1615         Exit Sub
    End If
1617     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1626     Set configManager = doc.ConfigurationManager
1627     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1629     existing = doc.GetConfigurationNames()
1630     If Not IsEmpty(existing) Then
1631         For Each item In existing
1632             If Len(names) > 0 Then names = names & ", "
1633             names = names & CStr(item)
1634             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1638     Set config = configManager.ActiveConfiguration
1639     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1641     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1644     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1645     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1647     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1649     If config.Name <> configName Then
1650         RecordMitigation "configuration-activate-after-add", True, True
1651         ActivateConfiguration doc, configName, "the new configuration"
1652         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1654     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1657         instance = CStr(components(CStr(item)).Name2)
1658         statuses = ""
1659         For attempt = 0 To 1
1660             If attempt = 1 Then
1661                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1663                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1666             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1668             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1669             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1670             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1672             status = component.SetSuppression2(0)
1673             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1674             If status = swSuppressionChangeOk Then
1675                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1676                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1677                 Exit For
            End If
        Next attempt
1680         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1682     wanted = master
1683     If requestedActive <> "master" Then wanted = configName
1684     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1686     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1688     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1689     Set entry = CreateObject("Scripting.Dictionary")
1690     entry("kind") = "configuration"
1691     entry("master") = master
1692     entry("name") = configName
1693     entry("active") = wanted
1694     entry("targets") = targets
1695     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1697     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1705     Set configManager = doc.ConfigurationManager
1706     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1708     Set config = configManager.ActiveConfiguration
1709     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1711     states = config.GetDisplayStates()
1712     If Not IsEmpty(states) Then
1713         For Each item In states
1714             If Len(names) > 0 Then names = names & ", "
1715             names = names & CStr(item)
1716             defaultState = CStr(item)
1717             count = count + 1
        Next item
    End If
1720     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1721     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1723     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1725     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1726     For Each item In targets
1727         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1729         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1731         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1733             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1735             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1737             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1738             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1741     wanted = defaultState
1742     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1744     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1745     Set entry = CreateObject("Scripting.Dictionary")
1746     entry("kind") = "display_state"
1747     entry("default") = defaultState
1748     entry("name") = stateName
1749     entry("active") = wanted
1750     entry("targets") = targets
1751     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1753     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1758     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1760     everyComponent = AssemblyDocument(model).GetComponents(True)
1761     If Not IsEmpty(everyComponent) Then
1762         For Each item In everyComponent
1763             Set component = item
    stepLabel = currentIdentity & ": Name2"
1765             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1768     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1776     existing = model.GetConfigurationNames()
1777     For Each item In existing
1778         If Len(names) > 0 Then names = names & ", "
1779         names = names & CStr(item)
1780         count = count + 1
1781         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1783     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1785     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1787     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1789     active = config.Name
1790     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1791     Set instanceMap = entry("components")
1792     For Each item In existing
1793         ActivateConfiguration model, CStr(item), "saved configuration"
1794         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1796         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1798             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1799             Set component = parts(CStr(instanceMap(label)))
1800             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1802             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1805     ActivateConfiguration model, active, "saved configuration (reactivating)"
1806     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1811     Set parts = SavedComponents(model)
1812     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1814     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1816         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1817         Set component = parts(CStr(instanceMap(label)))
1818         expected = swComponentVisible
1819         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1821         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1829     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1831     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1833     states = config.GetDisplayStates()
1834     For Each item In states
1835         If Len(names) > 0 Then names = names & ", "
1836         names = names & CStr(item)
1837         count = count + 1
1838         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1840     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1842     CheckVisibility model, entry, CStr(entry("active"))
1843     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1845         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1846         CheckVisibility model, entry, CStr(item)
    Next item
1848     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1855     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1856     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1857     Require model, "The saved assembly could not be reopened to read its states back"
1858     On Error GoTo Failed
1859     For Each entry In stateChecks
1860         If Len(report) > 0 Then report = report & "; "
1861         If CStr(entry("kind")) = "configuration" Then
1862             report = report & ReadBackConfiguration(model, entry)
        Else
1864             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1868     app.CloseDoc model.GetTitle()
1869     CheckSavedStates = "saved file read back: " & report
1870     Exit Function
Failed:
1872     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1874     app.CloseDoc model.GetTitle()
1875     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1880     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1882     Set feature = doc.FirstFeature()
1883     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1885         If feature.GetTypeName2() = "RefPlane" Then
1886             If count = wanted Then Exit Do
1887             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1890         Set feature = feature.GetNextFeature()
    Loop
1892     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1894     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1896     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1897     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1899         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1900         Require feature, "Reference plane failed"
1901         Set feature = NewestFeature()
    End If
1903     Require feature, "Reference plane failed"
1904     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1910     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1912     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1914     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1915     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1917     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1919     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1921     doc.ClearSelection2 True
1922     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1924     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1925     Set WorldAxis = NewestFeature()
1926     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1932     Set vertex = edge.GetStartVertex()
1933     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1935     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1937     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1938     For i = 0 To 1
1939         Set vertex = vertices(i)
1940         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1942         point = vertex.GetPoint()
1943         If PointDistance(point, startPoint) <= 0.0000001 Then
1944             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1946             radii(i) = endRadius
        Else
1948             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1951     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1952     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1956     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1962     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1963     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1965     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1970     ReDim result(LBound(values) To UBound(values))
1971     For i = LBound(values) To UBound(values)
1972         result(i) = CDbl(values(i))
    Next i
1974     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1979     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1981     Set point = app.GetMathUtility().CreatePoint(coordinates)
1982     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1984     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1986     Set point = point.MultiplyTransform(sketchTransform)
1987     Require point, "Math point transform failed"
1988     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1991         values = point.ArrayData
1992         RecordMitigation "arraydata-copy-always"
1993         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1994             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1996             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
2000         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2011     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2012     matrix = TransformValues(sketchTransform)
2013     If Not MatrixUsable(matrix) Then Exit Function
2014     localValues = MatrixPoint(matrix, x, y, z)
2015     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
2016     RecordMitigation "localpoint-arraydata-mismatch"
2017     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2020     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2029     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2030     If planar Then
2031         mapped = PlaneMap(x, y, z)
2032         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2033             RecoverLocalPoint = mapped
2034             Exit Function
        End If
    End If
2037     RecordMitigation "localpoint-zero-detected"
2038     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2039     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2040     If Not matrixLogged Then
2041         If IsArray(matrix) Then
2042             note = note & " matrix=" & NumberList(matrix)
        Else
2044             note = note & " matrix=unavailable"
        End If
2046         matrixLogged = True
    End If
2048     If MatrixUsable(matrix) Then
2049         localValues = MatrixPoint(matrix, x, y, z)
2050         If planar Then
2051             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2052                 RecordMitigation "localpoint-matrix-mismatch"
2053                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2054                 localValues = Empty
            End If
        End If
2057         If IsArray(localValues) Then
2058             RecordMitigation "localpoint-matrix"
2059             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2060             RecoverLocalPoint = localValues
2061             Exit Function
        End If
    End If
2064     If planar Then
2065         RecordMitigation "localpoint-planemap"
2066         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2067         RecoverLocalPoint = mapped
2068         Exit Function
    End If
2070     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2071     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2077     On Error GoTo Failed
2078     TransformValues = sketchTransform.ArrayData
2079     Exit Function
Failed:
2081     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2087     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2097     If Not IsArray(matrix) Then Exit Function
2098     first = LBound(matrix)
2099     If UBound(matrix) - first < 12 Then Exit Function
2100     For i = 0 To 12
2101         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2103     For i = 0 To 2
2104         For j = 0 To 2
2105             dot = 0#
2106             For k = 0 To 2
2107                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2109             expected = 0#
2110             If i = j Then expected = 1#
2111             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2114     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2120     first = LBound(matrix)
2121     scaleFactor = CDbl(matrix(first + 12))
2122     For j = 0 To 2
2123         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2125     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2130     For i = LBound(values) To UBound(values)
2131         If i > LBound(values) Then text = text & ","
2132         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2134     NumberList = text
End Function

Private Sub BeginEntity()
2138     If swMajor < 34 Then Exit Sub
2139     oldAddToDB = doc.SketchManager.AddToDB
2140     entityModeSaved = True
2141     doc.SketchManager.AddToDB = True
2142     RecordMitigation "addtodb-always"
2143     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2147     If Not entityModeSaved Then Exit Sub
2148     doc.SketchManager.AddToDB = oldAddToDB
2149     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2155     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2157     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2159     Set display = doc.AddDimension2(x, y, z)
2160     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2162     Set value = display.GetDimension2(0)
2163     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2165     value.SystemValue = size
2166     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2173     Set equations = doc.GetEquationMgr()
2174     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2176     index = equations.Add2(equations.GetCount(), text, True)
2177     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2183     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2185     text = """" & target.FullName & """ = " & rightSide
2186     AddEquation text
2187     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2188     Set drivenDimensions(drivenCount) = target
2189     drivenExpected(drivenCount) = expected
2190     drivenLabels(drivenCount) = label & ": " & text
2191     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2196     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2198         measured = drivenDimensions(i).SystemValue
2199         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2207     Set feature = doc.FeatureByPositionReverse(0)
2208     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2210         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2212     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2218     Set feature = doc.FirstFeature()
2219     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2221         If feature.GetTypeName2() = wanted Then
2222             Set FindFeature = feature
2223             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2226         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2232     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2233     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
2240     On Error Resume Next
    stepLabel = currentIdentity & ": CreateMassProperty2" & " " & apiInputs & " " & callInputs
2242     Set massProperty = doc.Extension.CreateMassProperty2()
2243     If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": UseSystemUnits"
2245     massProperty.UseSystemUnits = True
2246     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": AccuracyLevel"
2248     massProperty.AccuracyLevel = 2
2249     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": IncludeHiddenBodiesOrComponents"
2251     massProperty.IncludeHiddenBodiesOrComponents = True
2252     Err.Clear
    stepLabel = currentIdentity & ": Recalculate"
2254     massProperty.Recalculate
2255     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": Volume"
2257     value = CDbl(massProperty.Volume) * 1000000000#
2258     If Err.Number <> 0 Then GoTo Finish
2259     If value > 0 Then AccurateVolume = value
Finish:
2261     If Err.Number <> 0 Then failure = CleanError(Err.Description)
2262     Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
2268     bodies = SolidBodies()
2269     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2271         properties = body.GetMassProperties(1#)
2272         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2274     volumeBodySum = total * 1000000000#
2275     accurate = AccurateVolume(failure)
2276     volumeFailure = failure
2277     If accurate > 0 Then
2278         volumeRoute = "IMassProperty2.AccuracyLevel=2"
2279         MeasuredVolume = accurate
    Else
2281         volumeRoute = "body-sum"
2282         MeasuredVolume = volumeBodySum
    End If
2284     volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2290     bodies = SolidBodies()
2291     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2293         properties = body.GetMassProperties(1#)
2294         total = total + CDbl(properties(LBound(properties) + 3))
2295         For i = 0 To 2
2296             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2299     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2300     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2307     direction(axisIndex) = side
2308     bodies = SolidBodies()
2309     first = True
2310     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2312         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2313         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2318         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2319         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2325     measured = MeasuredVolume()
2326     tolerance = 0.0001 * Abs(expected)
2327     If tolerance < 0.05 Then tolerance = 0.05
2328     AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
2329     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2330     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2335     measured = MeasuredExtreme(axisIndex, side)
2336     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2337     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2338     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2343     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2344     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2345     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2350     Set feature = FindFeature("SheetMetal")
2351     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2353     Set sheetData = feature.GetDefinition()
2354     Require sheetData, "Sheet-Metal feature data unavailable"
2355     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2360             Set allowance = sheetData.GetCustomBendAllowance()
2361             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2363             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2365             measured = allowance.KFactor
    End Select
2367     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2368     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2372     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2373     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2379     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2381         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2382         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2384         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2386         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2391     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2392     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2402     baseRoute = ""
2403     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2404     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2405     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2407     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2408     If Not feature Is Nothing Then
2409         baseRoute = "insert"
2410         Set BaseFlangeFeature = feature
2411         Exit Function
    End If
2413     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2417     RecordMitigation "baseflange-doc-example", True, True
2418     PrepareBaseFlange profileFeature, kFactor, False
2419     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2421     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2422     If Not feature Is Nothing Then
2423         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2425         Set sheet = FindFeature("SheetMetal")
2426         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2428         Set sheetData = sheet.GetDefinition()
2429         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2431         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2433         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2435         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2437         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2439         sheetData.ReleaseSelectionAccess
2440         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2441         baseRoute = "insert"
2442         Set BaseFlangeFeature = feature
2443         Exit Function
    End If
2445     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2447     RecordMitigation "baseflange-featuredata", True, True
2448     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2449     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2451     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2452     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2454     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2456     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2459     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2461         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2463         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2466         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2469     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2471     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2473     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2475     Set feature = doc.FeatureManager.CreateFeature(baseData)
2476     If Not feature Is Nothing Then
2477         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2478         baseRoute = "featuredata"
2479         Set BaseFlangeFeature = feature
2480         Exit Function
    End If
2482     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2483     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2489     Set flange = FindFeature("SMBaseFlange")
2490     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2492     Set baseFlangeData = flange.GetDefinition()
2493     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2495     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2496     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2498         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2500         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2503         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2505         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2508     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2510     baseFlangeData.ReleaseSelectionAccess
2511     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2512     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2517     near = MeasuredExtreme(axisIndex, -side)
2518     far = MeasuredExtreme(axisIndex, side)
2519     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2520         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2522         BaseFlangeSide = "wrong"
    Else
2524         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2529     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2534     doc.EditUndo2 1
2535     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2544     Set profileFeature = lastFeature
2545     Require profileFeature, "Base flange profileFeature sketch missing"
2546     origin = planeOffset * 1000#
2547     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2549     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2550     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2551     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2552     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2554         RecordMitigation "baseflange-thicken-reverse", True, True
2555         BaseFlangeUndo
2556         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2557         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2558         If verdict = "ok" Then
2559             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2561             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2564             RecordMitigation "baseflange-reverse-direction", True, True
2565             BaseFlangeUndo
2566             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2567             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2568             If verdict = "ok" Then
2569                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2571                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2574                 RecordMitigation "baseflange-modify-reverse", True, True
2575                 BaseFlangeUndo
2576                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2577                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2578                 For Each member In Array("ReverseThickness", "ReverseDirection")
2579                     If verdict = "ok" Then Exit For
2580                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2581                     FlipBuiltBaseFlange CStr(member), tried
2582                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2583                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2584                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2585                         FlipBuiltBaseFlange CStr(member), tried
2586                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2589                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2590                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2594     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2595     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2604     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2606     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2607     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2609     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2611     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2613     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2615     Set profileSketch = doc.SketchManager.ActiveSketch
2616     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2618     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2619     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2620     If IsArray(spanStart) Then
2621         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2622         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2623         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2627         doc.ClearSelection2 True
2628         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2630         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2632         segments = profileSketch.GetSketchSegments()
2633         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2634         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2636         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2638         Set endPoint = profileLine.GetEndPoint2()
2639         Require startPoint, "Converted flange edge has no start point"
2640         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2642         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2644         pb = Array(endPoint.X, endPoint.Y, 0#)
2645         count = 4
    End If
2647     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2648     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2649     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2650     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2651     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2652     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2653     For i = 0 To count - 2
2654         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2655         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2657         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2658         EndEntity
2659         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2662     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2664     doc.SketchManager.InsertSketch True
2665     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2669     Set flangeEdges(0) = edge
2670     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2671     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2679     ReDim edges(count - 1)
2680     ReDim sketches(count - 1)
2681     For i = 0 To count - 1
2682         Set edges(i) = flangeEdges(i)
2683         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2686     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2687     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2688     edgeList = edges
2689     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2691     result = flangeData.AddEdges(edgeList, sketchList)
2692     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2694     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2696     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2698     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2700     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2702     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2704     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2706     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2708     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2710     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2712     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2713     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2715         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2717         flangeData.UseReliefRatio = (reliefMode = 1)
2718         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2720             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2723             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2725             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2729     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2730     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2732     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2733     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2735     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2736     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2737         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2739     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2745     If reliefType = swCornerCircularRelief Then
2746         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2748         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2750         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2752         kept = cornerItem.SlotLength
    Else
2754         Exit Sub
    End If
2756     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2763     lengthMode = probeCandidate
2764     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2765     MultiEdgeLength = height
2766     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2767     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2768     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2778     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2780     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2782     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2783     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2785     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2787     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2788     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2792         RecordMitigation "corner-relief-body-scope", True, True
2793         bodyList = SolidBodies()
2794         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2795         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2797         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2799         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2800         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2801         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2802         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2804         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2805         If reliefError = swCornerReliefError_InvalidBody Then
2806             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2808             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2809             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2811             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2813         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2815     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2816     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2817     For index = LBound(corners) To UBound(corners)
2818         Set cornerItem = corners(index)
2819         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2821             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2823             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2825             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2830     For index = LBound(corners) To UBound(corners)
2831         Set cornerItem = corners(index)
2832         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2835     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2836     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2837     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2847     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2849     b = edge.GetEndVertex().GetPoint()
2850     length = PointDistance(a, b)
2851     If kind = "width" Then
2852         If PointDistance(corner, b) < 0.000000001 Then
2853             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2855             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2857         startAt = firstValue: endAt = firstValue + secondValue
    Else
2859         k = 0
2860         For i = 1 To 2
2861             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2863         If b(k) < a(k) Then
2864             swap = a: a = b: b = swap
        End If
2866         startAt = firstValue: endAt = length - secondValue
    End If
2868     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2869     For i = 0 To 2
2870         unit(i) = (b(i) - a(i)) / length
2871         startPoint(i) = a(i) + unit(i) * startAt
2872         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2874     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2881     first = LBound(matrix)
2882     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2883     length = Sqr(du * du + dv * dv)
2884     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2885     nu = -dv / length: nv = du / length
2886     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2887     If component * side < 0 Then
2888         nu = -nu: nv = -nv: component = -component
    End If
2890     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2891     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2902     candidate = probeCandidate
2903     If Len(candidate) = 0 Then candidate = "reverse-false"
2904     reverseSide = (Right$(candidate, 12) = "reverse-true")
2905     before = MeasuredExtreme(hemAxis, 1)
2906     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2907     target(0) = x: target(1) = y: target(2) = z
2908     If Left$(candidate, 15) = "edge-other-face" Then
2909         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2912     doc.ClearSelection2 True
2913     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2914     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2916     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2917     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2919     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2920     after = MeasuredExtreme(hemAxis, 1)
2921     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2922     added = volumeAfter - volumeBefore
2923     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2924     If added < 0.001 Then
2925         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2926         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2928     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2929     middle = before - thickness * 1000# / 2#
2930     delta = centroid - middle
2931     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2932     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2933     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2934     probeNote = noteText
2935     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2940     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2941     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2942         RecordMitigation "hem-edge-at-flange-top", False, True
2943         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2948     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2958     matrix = view.ModelToViewTransform.ArrayData
2959     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2960     first = LBound(matrix)
2961     For i = 0 To 5
2962         ones = 0
2963         zeros = 0
2964         For j = 0 To 2
2965             If i < 3 Then
2966                 value = CDbl(matrix(first + 3 * i + j))
            Else
2968                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2970             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2971             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2973         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2975     For i = 0 To 2
2976         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2983     first = LBound(matrix)
2984     For j = 0 To 2
2985         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2987     For i = 0 To 2
2988         For j = 0 To 2
2989             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2992     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2996     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3004     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3009     For i = 0 To 2
3010         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3012     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3018     stored = record(key)
3019     If convert = 0 Then
3020         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3022         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
3033     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
3035     matrix = view.ModelToViewTransform.ArrayData
3036     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
3038     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3039     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3040     Set found = New Collection
3041     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3043         Set curve = entity.GetCurve()
3044         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3046             If curve.IsLine() Then
3047                 Set record = CreateObject("Scripting.Dictionary")
3048                 record("kind") = "line"
3049                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3051                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3053                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3055                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3058                 parameters = curve.CircleParams
3059                 Set record = CreateObject("Scripting.Dictionary")
3060                 record("kind") = "circle"
3061                 Set record("entity") = entity
3062                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3064                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3069     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3070     chosen = -1
3071     For convert = 0 To 1
3072         ok = True
3073         For Each record In found
3074             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3075             If record("kind") = "line" Then
3076                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3079         If ok Then
3080             chosen = convert
3081             Exit For
        End If
    Next convert
3084     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3085     spaceName = IIf(chosen = 0, "model", "view")
3086     For Each record In found
3087         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3088         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3090     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3096     For Each record In records
3097         If record("kind") = "line" Then
3098             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3099                 Set PlanSingle = record
3100                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3109     For Each record In records
3110         If record("kind") = "circle" Then
3111             If NearFlat(record("a"), point) Then
3112                 Set PlanReference = record
3113                 Exit Function
            End If
        End If
    Next record
3117     For Each record In records
3118         If record("kind") = "line" Then
3119             a = record("a")
3120             b = record("b")
3121             runX = b(0) - a(0)
3122             runY = b(1) - a(1)
3123             size = Sqr(runX * runX + runY * runY)
3124             If size > 0.000000001 Then
3125                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3126                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3127                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3128                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3129                         Set PlanReference = record
3130                         Exit Function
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
3142     dx = second(0) - first(0)
3143     dy = second(1) - first(1)
3144     length = Sqr(dx * dx + dy * dy)
3145     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3146     Set lineRecord = PlanSingle(records, first, second)
3147     If Not lineRecord Is Nothing Then
3148         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3150         DimensionPlan.Add lineRecord
3151         Exit Function
    End If
3153     Set one = PlanReference(records, first, dx / length, dy / length)
3154     Set two = PlanReference(records, second, dx / length, dy / length)
3155     If one Is Nothing Or two Is Nothing Then Exit Function
3156     If one Is two Then Exit Function
3157     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3159     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3161     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3165     On Error GoTo Failed
3166     Pick entity, appendSelection, 0
3167     TryPick = True
3168     Exit Function
Failed:
3170     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3177     doc.ClearSelection2 True
3178     If source Is Nothing Then
3179         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3181         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3184         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3186         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3188         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3190     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3192     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3194     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3195         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3197         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3199         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3201         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3202         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3204     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3210     For Each record In plan
3211         If Len(kinds) > 0 Then kinds = kinds & "+"
3212         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3215     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3217     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3219     doc.ClearSelection2 True
3220     Set pickView = view
3221     i = 0
3222     For Each record In plan
3223         If Not TryPick(record("entity"), i > 0) Then
3224             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3226             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3227             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3229         i = i + 1
    Next record
3231     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3233     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3235     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3237     Set display = doc.AddDimension2(textX, textY, 0#)
3238     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3240     Set dimensionValue = display.GetDimension2(0)
3241     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3243     measured = dimensionValue.SystemValue / 0.001
3244     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3246     doc.ClearSelection2 True
3247     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3253     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3255     Set view = drawingInterface.GetFirstView()
3256     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3258         Set display = view.GetFirstDisplayDimension5()
3259         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3261             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3262             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3264             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3266             If seen.Exists(key) Then
3267                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3270                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3273             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3276         Set view = view.GetNextView()
    Loop
3278     For i = LBound(expected) To UBound(expected)
3279         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3281         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3282         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3284             seen.Remove key
        Else
3286             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3290     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3291     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3302     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3304     Set sheetObject = drawingInterface.GetCurrentSheet()
3305     Require sheetObject, "The new drawing has no current sheet"
3306     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3308     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3309     labels = Array("base", "vertical", "beside")
3310     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3311     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3312     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3313     For k = 0 To 2
3314         Set activeView = views(k)
3315         axes(k) = ViewDrop(activeView)
3316         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3318         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3320     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3321     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3322     ReDim expected(UBound(dims))
3323     For index = 0 To UBound(dims)
3324         dimensionItem = dims(index)
3325         expected(index) = CDbl(dimensionItem(0))
3326         chosenView = -1
3327         For k = 0 To 2
3328             If Not cacheDone(k) Then
3329                 Set activeView = views(k)
3330                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3331                 cacheDone(k) = True
            End If
3333             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3334             If Not plan Is Nothing Then
3335                 chosenView = k
3336                 Exit For
            End If
        Next k
3339         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3340         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3342         outline = activeView.GetOutline()
3343         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3344         text = ""
    stepLabel = currentIdentity & ": Count"
3346         For k = 0 To plan.Count - 1
3347             If k > 0 Then text = text & " + "
3348             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3351         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3353     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3360     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3362     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3363     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3365     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3366     If Err.Number = 0 Then SaveFile path
3367     failureNumber = Err.Number
3368     failure = Err.Description
3369     failingStep = stepLabel
3370     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3372     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3373     stepLabel = failingStep
3374     On Error GoTo 0
3375     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3376     stepLabel = currentIdentity & ": DXF file check"
3377     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3379     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3381     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3383     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3388     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3389     Set BreakCornerFeature = NewestFeature()
3390     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3392     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3398     Set FoldedFlatPattern = FindFeature("FlatPattern")
3399     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3401     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3402     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3403     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3415     along = distance: across = distance * Tan(angle)
3416     If wantFlipped Then
3417         wanted = across: other = along
    Else
3419         wanted = along: other = across
    End If
3421     flipBit = wantFlipped
3422     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3424         doc.ClearSelection2 True
3425         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3426         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3428         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3429         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3430         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3432         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3433         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3434         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3435         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3436         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3438         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3440         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3442         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3443         flipBit = Not flipBit
    Next attempt
3445     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3446     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3453     RecordMitigation "fillet3-variable-doc-example", True, True
3454     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3456     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3458         doc.ClearSelection2 True
3459         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3462     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3463     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3474     RecordMitigation "fillet-variable-featuredata", True, True
3475     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3476     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3477     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3479     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3481     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3482     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3484     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3485     Set edgeArray(0) = edge
3486     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3488     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3490     count = filletData.FilletItemsCount
3491     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3493         RecordMitigation "fillet-variable-access-selections", True, True
3494         firstCount = count
3495         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3496         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3498         accessed = filletData.AccessSelections(doc, Nothing)
3499         failureNumber = Err.Number
3500         failure = Err.Description
3501         Err.Clear
3502         On Error GoTo 0
3503         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3507             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3508             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3510         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3512         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3514         count = filletData.FilletItemsCount
3515         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3517             If accessed Then filletData.ReleaseSelectionAccess
3518             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3520         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3523     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3525     Set ends(1) = edge.GetEndVertex()
3526     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3528         Set filletItem = filletData.GetFilletItemAtIndex(index)
3529         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3530         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3532         point = filletItem.GetPoint()
3533         failure = Err.Description
3534         If Err.Number <> 0 Then point = Empty
3535         Err.Clear
3536         On Error GoTo 0
3537         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3538         matched = -1
3539         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3541             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3543         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3544         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3545         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3547         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3550     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3552     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3553     If VariableFilletFeatureData Is Nothing Then
3554         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3556         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3562     IsFilletCandidate = (itemName = "fillet3-edge-only-var-flag" Or itemName = "fillet3-edge-zero-arrays" Or itemName = "fillet3-control-points-mark256" Or itemName = "createfeature-vertex-radii")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3567     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3568     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3574     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3576     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3577     If Err.Number <> 0 Then
3578         Err.Clear
3579         SelectionDetail = "sel=?"
3580         Exit Function
    End If
3582     For i = 1 To total
3583         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3585         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3594         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3596         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3598     Err.Clear
3599     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3605     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3607     point = vertex.GetPoint()
3608     If Err.Number <> 0 Or Not IsArray(point) Then
3609         Err.Clear
3610         VertexText = "?"
3611         Exit Function
    End If
3613     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3619     ItemKind = "?"
3620     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3622     found = target.GetPoint()
3623     If Err.Number = 0 Then
3624         ItemKind = "V"
3625         Exit Function
    End If
3627     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3629     Set found = target.GetCurve()
3630     If Err.Number = 0 Then ItemKind = "E"
3631     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3637     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3639     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3640     If Err.Number <> 0 Or filletData Is Nothing Then
3641         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3642         Err.Clear
3643         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3646     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3648     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3650     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3652     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3653     Set edgeArray(0) = edge
3654     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3656     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3658     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3660     Set item = filletData.GetFilletItemAtIndex(0)
3661     If item Is Nothing Then
3662         text = text & " item0=none"
    Else
3664         text = text & " item0=" & ItemKind(item)
    End If
3666     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3667     Err.Clear
3668     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
3673     If Len(steps) > 0 Then steps = steps & " "
3674     If Err.Number <> 0 Then
3675         steps = steps & label & "=ERR"
    Else
3677         steps = steps & label & "=ok"
    End If
3679     Err.Clear
End Sub

Private Function FilletCreateFeatureRoute(ByVal edge As Object, ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 14 candidate createfeature-vertex-radii (the Python twin's variable_fillet_createfeature): CreateDefinition(swFmFillet), Initialize(VariableRadius),
    ' Edges, SetRadius on the two end VERTICES, then IFeatureManager.CreateFeature. Never ModifyDefinition, never AccessSelections; never fatal.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, steps As String, count As Long, ok As Boolean
    Dim radius0 As Double, radius1 As Double, created As Object
3687     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3689     doc.ClearSelection2 True
3690     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3692     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3693     If Err.Number <> 0 Or filletData Is Nothing Then
3694         NoteAdd "def=none " & Left$(Err.Description, 40)
3695         Err.Clear
3696         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3699     ok = filletData.Initialize(swFeatureFilletType_VariableRadius)
3700     If Err.Number = 0 Then
3701         steps = "init=" & IIf(ok, "T", "F")
    Else
3703         steps = "init=ERR"
    End If
3705     Err.Clear
    stepLabel = currentIdentity & ": IsMultipleRadius"
3707     filletData.IsMultipleRadius = True
3708     FilletStepNote steps, "mr"
    stepLabel = currentIdentity & ": DefaultRadius"
3710     filletData.DefaultRadius = startRadius
3711     FilletStepNote steps, "dr"
3712     Set edgeArray(0) = edge
3713     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3715     filletData.Edges = edgeList
3716     FilletStepNote steps, "edges"
3717     count = -9
    stepLabel = currentIdentity & ": FilletItemsCount"
3719     count = filletData.FilletItemsCount
3720     steps = steps & " n=" & CStr(count)
3721     Err.Clear
    stepLabel = currentIdentity & ": SetRadius"
3723     filletData.SetRadius vertex0, startRadius
3724     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
3726     filletData.SetRadius vertex1, endRadius
3727     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
3729     radius0 = filletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
3731     radius1 = filletData.GetRadius(vertex1) * 1000#
3732     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
3733     Err.Clear
3734     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3736     Set created = doc.FeatureManager.CreateFeature(filletData)
3737     If Err.Number <> 0 Then
3738         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
3739         Err.Clear
3740         Exit Function
    End If
3742     Set FilletCreateFeatureRoute = created
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 14 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): three FeatureFillet3 calls (edge alone with the
    ' VarRadiusType bit, edge alone with placeholder arrays, edge plus its end vertices as control points at mark 256) and one CreateFeature route.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long, i As Long
    Dim startRadius As Double, endRadius As Double, chosen As String, beforeName As String, returnText As String
    Dim zeroArray(0) As Double, zero As Variant
3752     chosen = probeCandidate
3753     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3754     options = 1 Or 4 Or 64 Or 128
3755     If chosen = "fillet3-edge-zero-arrays" Then options = 1 Or 64 Or 128 Or straight
3756     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3757     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3759     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3761     Set vertices(1) = edge.GetEndVertex()
3762     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3763     beforeName = NewestName()
3764     returnText = "none"
3765     If chosen = "createfeature-vertex-radii" Then
3766         Set feature = FilletCreateFeatureRoute(edge, vertices(0), vertices(1), startRadius, endRadius)
    Else
    stepLabel = currentIdentity & ": ClearSelection2"
3769         doc.ClearSelection2 True
3770         Pick edge, False, 1
3771         If chosen = "fillet3-control-points-mark256" Then
3772             For i = 0 To 1
3773                 Pick vertices(i), True, 256
            Next i
        End If
3776         NoteAdd "before call " & SelectionDetail()
3777         zeroArray(0) = 0#
3778         zero = zeroArray
3779         Select Case chosen
            Case "fillet3-edge-only-var-flag"
    stepLabel = currentIdentity & ": FeatureFillet3"
3782                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, startRadius, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
            Case "fillet3-edge-zero-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
3785                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, startRadius, 0#, 1, 0, 0, radii, zero, zero, zero, zero, zero, zero)
            Case "fillet3-control-points-mark256"
    stepLabel = currentIdentity & ": FeatureFillet3"
3788                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, startRadius, 0#, 1, 0, 0, radii, zero, zero, zero, radii, zero, zero)
            Case Else
3790                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
3793     If Not feature Is Nothing Then returnText = "feature"
3794     NoteAdd "ret=" & returnText
3795     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3797         Set newest = NewestFeature()
3798         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3800             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3802                 NoteAdd "newest=" & newest.Name
3803                 Set feature = newest
            End If
        End If
    End If
3807     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3811     If value Then
3812         YesNo = "True"
    Else
3814         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3823     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3825     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3827     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3828     If selected Or after = before + 1 Then
3829         If Not selected Then
3830             RecordMitigation "feature-select2-false-but-selected", True, True
3831             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3833         Exit Sub
    End If
3835     If Len(byNameType) > 0 Then
3836         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3838         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3840         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3841             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3842             Exit Sub
        End If
    End If
3845     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3851     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3852     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3854         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3856         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3858         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3859         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3860         If grew = 1 Then
3861             If i > 0 Then
3862                 RecordMitigation "start-point-select-type", True, True
3863                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3865             SelectStartPoint = CStr(kinds(i))
3866             Exit Function
        End If
    Next i
3869     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3875     If candidate Is Nothing Then
3876         Set made = NewestFeature()
    Else
3878         Set made = candidate
    End If
3880     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3882     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3884     shown = made.Name
3885     For Each piece In Split(LCase$(wanted), "|")
3886         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3888     If shown = beforeName Or Not found Then
3889         stepLabel = currentIdentity & ": " & apiName
3890         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3892     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3897     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3899     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3903     If returned Then Exit Sub
3904     RecordMitigation "variable-helix-call-returned-false", False, True
3905     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3913     Set helixData = helix.GetDefinition()
3914     If helixData Is Nothing Then
3915         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3916         Exit Sub
    End If
3918     pitchCount = "n/a"
3919     If wantVariable Then
3920         pitchCount = "unreadable"
3921         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3923         pitchCount = CStr(helixData.PitchCount)
3924         If Err.Number <> 0 Then pitchCount = "unreadable"
3925         Err.Clear
3926         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3929     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3931     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3936     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3937     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3939         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3941     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3943         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3945     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3947         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3949     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3950     If wantVariable And IsNumeric(pitchCount) Then
3951         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3953     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3960     doc.ClearSelection2 True
3961     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3962     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3964     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3965     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3966     HelixReadBack made, expected, label, False, 0
3967     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
3976     chosen = probeCandidate
3977     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
3978     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
3980     doc.ClearSelection2 True
3981     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3983         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3985         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
3987         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3989     beforeName = NewestName()
3990     probeNote = ""
3991     NoteAdd chosen & ": Helixdef " & CStr(defined)
3992     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
3993     If Len(returns) > 0 Then returns = returns & " "
3994     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
3995     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
3997         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
3999         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
4001     For i = 1 To (UBound(regions) + 1) \ 3 - 1
4002         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
4003         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
4005     NoteAdd returns
4006     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
4007     editing = "?"
4008     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4010     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
4011     Err.Clear
4012     On Error GoTo 0
4013     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
4015     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
4016     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
4017     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
4018     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
4019     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
4024     If failed Then
4025         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
4027         HelixReturnText = "-"
    ElseIf CBool(returned) Then
4029         HelixReturnText = "T"
    Else
4031         HelixReturnText = "F"
4032         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
4038     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
4040     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
4041     failed = (Err.Number <> 0)
4042     Err.Clear
4043     On Error GoTo 0
4044     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4049     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4051     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4052     failed = (Err.Number <> 0)
4053     Err.Clear
4054     On Error GoTo 0
4055     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4060     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4062     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4063     failed = (Err.Number <> 0)
4064     Err.Clear
4065     On Error GoTo 0
4066     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4071     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4073     returned = doc.ForceRebuild3(True)
4074     failed = (Err.Number <> 0)
4075     Err.Clear
4076     On Error GoTo 0
4077     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4082     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4091     Set reference = curveFeature.GetSpecificFeature2()
4092     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4094     Set firstEdge = reference.GetFirstSegment()
4095     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4097     Set curveObject = firstEdge.GetCurve()
4098     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4100     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4102     values = curveObject.Evaluate2(startParameter, 1)
4103     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4104     first = LBound(values)
4105     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4106     For i = 0 To 2
4107         helixStart(i) = CDbl(values(first + i))
4108         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4110     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4111     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4112     For i = 0 To 2
4113         helixTangent(i) = helixTangent(i) / length
    Next i
4115     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4122     Set reference = curveFeature.GetSpecificFeature2()
4123     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4125     Set edge = reference.GetFirstSegment()
4126     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4127     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4129         count = reference.GetSegmentCount()
4130         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4132             Set edge = reference.GetNextSegment()
4133             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4136     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4143     helixEndKnown = False
4144     On Error GoTo Unavailable
4145     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4147     Set curveObject = lastEdge.GetCurve()
4148     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4150     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4152     values = curveObject.Evaluate2(endParameter, 1)
4153     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4154     first = LBound(values)
4155     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4156     For i = 0 To 2
4157         helixEnd(i) = CDbl(values(first + i))
4158         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4160     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4161     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4162     For i = 0 To 2
4163         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4165     helixEndKnown = True
4166     Exit Sub
Unavailable:
4168     helixEndKnown = False
4169     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4176     Set edge = CurveEdge(curveFeature, wantEnd)
4177     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4179         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4182         Set vertex = edge.GetStartVertex()
    End If
4184     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4186     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4188     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4190     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4192     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4194     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4195     If wantEnd Then
4196         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4198         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4206     If PlaneHas("path-by-name") Then
4207         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4209         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4212     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4213     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4215         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4217         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4218         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4221         Set reference = curveFeature.GetSpecificFeature2()
4222         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4224         count = reference.GetSegmentCount()
4225         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4227         Set edge = reference.GetFirstSegment()
4228         For i = 1 To count
4229             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4231             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4233             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4235             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4237             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4240         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4241         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4243         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4252     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4254         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4256     SelectSweepPath curveFeature
4257     If PlaneHas("circular-profile") Then
4258         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4260         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4263         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4264         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4266         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4268         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4270         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4272         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4274         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4276         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4279         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4281     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4282         DiagEndFaces
4283         NoteProbe
    End If
4285     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4291     baseName = itemName
4292     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4293     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4298     PlaneBase = ""
4299     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4300     PlaneBase = probeCandidate
4301     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4306     PlaneHas = False
4307     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4312     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4317     For i = LBound(values) To UBound(values)
4318         If i > LBound(values) Then text = text & ","
4319         text = text & NoteNumber(CDbl(values(i)))
    Next i
4321     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4327     first = LBound(matrix)
4328     scaleFactor = CDbl(matrix(first + 12))
4329     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4330     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4331     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4332     For i = 0 To 2
4333         For j = 0 To 2
4334             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4337     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4341     diagLengthKnown = False
4342     diagLength = 0#
4343     diagEdges = 0
4344     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4345     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4353     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4354     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4355     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4356     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4357     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4358     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4359     text = text & " pierce=" & diagPierceText
4360     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4367     diagLengthKnown = False
4368     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4370     Set reference = curveFeature.GetSpecificFeature2()
4371     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4373     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4375     Set edge = reference.GetFirstSegment()
4376     For i = 1 To edgeCount
4377         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4379         Set curve = edge.GetCurve()
4380         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4382         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4384         total = total + curve.GetLength3(lowParameter, highParameter)
4385         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4387         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4389     diagLength = total * 1000#
4390     diagEdges = edgeCount
4391     diagLengthKnown = True
4392     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4394     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4401     diagCentreText = ""
4402     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4404     Set centrePoint = circleSegment.GetCenterPoint2()
4405     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4407     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4409     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4411     sz = centrePoint.Z
4412     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4414     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4415     If Err.Number <> 0 Then GoTo Finish
4416     If Not MatrixUsable(matrix) Then GoTo Finish
4417     model = MatrixInversePoint(matrix, sx, sy, sz)
4418     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4419     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4421     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4427     diagFacesText = ""
4428     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4430     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4431     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4432     For i = LBound(bodies) To UBound(bodies)
4433         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4435         faces = body.GetFaces()
4436         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4437         For j = LBound(faces) To UBound(faces)
4438             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4440             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4442                 box = face.GetBox()
4443                 If Err.Number = 0 And IsArray(box) Then
4444                     first = LBound(box)
4445                     count = count + 1
4446                     If count <= 3 Then
4447                         If Len(text) > 0 Then text = text & ";"
4448                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4451                 Err.Clear
            End If
4453             Err.Clear
        Next j
    Next i
4456     diagFacesText = text
4457     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4459     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4464     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4471     doc.SketchManager.Insert3DSketch True
4472     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4473     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4475     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4476     EndEntity
4477     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4479     doc.SketchManager.Insert3DSketch True
4480     Set sketchFeature = NewestFeature()
4481     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4483     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4485     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4487     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4489     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4497     DiagReset
4498     CurveStart curveFeature
4499     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4500     note = ""
4501     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4502     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4504     CurveEnd curveFeature
4505     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4506     DiagCurveLength curveFeature
4507     chosen = PlaneBase()
4508     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4510     doc.ClearSelection2 True
4511     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4512     first = swRefPlaneReferenceConstraint_Perpendicular
4513     second = swRefPlaneReferenceConstraint_Coincident
4514     If chosen = "origin-on-curve" Then
4515         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4516         second = 0
4517         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4519         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4521         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4523         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4525     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4526     NoteProbe
4527     summary = SelectionSummary()
4528     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4530     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4531     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4532     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4537     If helixStartKnown Then
4538         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4540         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4548     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4550     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4551     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4552     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4553     first = LBound(matrix)
4554     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4555     If dotValue > 1# Then dotValue = 1#
4556     If dotValue < 0.000000000001 Then
4557         angle = 1.5707963267949
    Else
4559         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4561     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4563     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4564     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4565     NoteProbe
4566     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4569         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4570         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4571         If dotValue > 1# Then dotValue = 1#
4572         If dotValue < 0.000000000001 Then
4573             farAngle = 1.5707963267949
        Else
4575             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4577         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4579         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4580             RecordMitigation "profile-plane-through-curve-end", True, True
4581             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4582             For i = 0 To 2
4583                 helixStart(i) = helixEnd(i)
4584                 helixTangent(i) = helixEndTangent(i)
            Next i
4586             localValues = farValues
4587             angle = farAngle
4588             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4591     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4592     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4598     doc.ClearSelection2 True
4599     sketchPlane = "on_plane"
4600     Require planeFeature, "Profile plane was not built"
4601     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4603     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4605     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4610     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4611     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4612     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4619     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4621         diagPierceText = "off"
4622         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4623         Exit Sub
    End If
4625     diagPierceText = "on"
4626     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4628     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4630     Set centrePoint = circleSegment.GetCenterPoint2()
4631     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4633     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4635     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4637     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4639     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4641     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4642     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4644     doc.SketchAddConstraints "sgATPIERCE"
4645     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4646     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4648     doc.ClearSelection2 True
4649     Exit Sub
Skipped:
4651     reason = Err.Description
4652     On Error Resume Next
4653     RecordMitigation "pierce-relation-skipped", True, True
4654     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4655     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4657     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4661     Select Case index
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
4773     Select Case index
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
4885     Select Case index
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
4897     Select Case index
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
5009     checkFailures = ""
5010     checkReport = ""
5011     Select Case index
        Case 0
5013             ExpectVolume 6000.0#
5014             ExpectBound 0, -1, -10.0#
5015             ExpectBound 1, -1, -15.0#
5016             ExpectBound 2, -1, 0.0#
5017             ExpectBound 0, 1, 10.0#
5018             ExpectBound 1, 1, 15.0#
5019             ExpectBound 2, 1, 10.0#
        Case 1
5021             ExpectVolume 7200.0#
5022             ExpectBound 0, -1, -10.0#
5023             ExpectBound 1, -1, -15.0#
5024             ExpectBound 2, -1, 0.0#
5025             ExpectBound 0, 1, 10.0#
5026             ExpectBound 1, 1, 15.0#
5027             ExpectBound 2, 1, 12.0#
        Case 2
5029             ExpectVolume 62831.85#
5030             ExpectBound 0, -1, -30.0#
5031             ExpectBound 1, -1, -30.0#
5032             ExpectBound 2, -1, 0.0#
5033             ExpectBound 0, 1, 30.0#
5034             ExpectBound 1, 1, 30.0#
5035             ExpectBound 2, 1, 40.0#
        Case 3
5037             ExpectVolume 47123.89#
5038             ExpectBound 2, -1, 0.0#
5039             ExpectBound 2, 1, 40.0#
        Case 4
5041             ExpectVolume 5803.65#
5042             ExpectBound 0, -1, -10.0#
5043             ExpectBound 1, -1, -15.0#
5044             ExpectBound 2, -1, 0.0#
5045             ExpectBound 0, 1, 10.0#
5046             ExpectBound 1, 1, 15.0#
5047             ExpectBound 2, 1, 10.0#
        Case 5
5049             ExpectVolume 5671.7#
5050             ExpectBound 0, -1, -10.0#
5051             ExpectBound 1, -1, -15.0#
5052             ExpectBound 2, -1, 0.0#
5053             ExpectBound 0, 1, 10.0#
5054             ExpectBound 1, 1, 15.0#
5055             ExpectBound 2, 1, 10.0#
        Case 6
5057             ExpectVolume 5991.42#
5058             ExpectBound 0, -1, -10.0#
5059             ExpectBound 1, -1, -15.0#
5060             ExpectBound 2, -1, 0.0#
5061             ExpectBound 0, 1, 10.0#
5062             ExpectBound 1, 1, 15.0#
5063             ExpectBound 2, 1, 10.0#
        Case 7
5065             ExpectVolume 5980.69#
5066             ExpectBound 0, -1, -10.0#
5067             ExpectBound 1, -1, -15.0#
5068             ExpectBound 2, -1, 0.0#
5069             ExpectBound 0, 1, 10.0#
5070             ExpectBound 1, 1, 15.0#
5071             ExpectBound 2, 1, 10.0#
        Case 8
5073             ExpectVolume 5982.83#
5074             ExpectBound 0, -1, -10.0#
5075             ExpectBound 1, -1, -15.0#
5076             ExpectBound 2, -1, 0.0#
5077             ExpectBound 0, 1, 10.0#
5078             ExpectBound 1, 1, 15.0#
5079             ExpectBound 2, 1, 10.0#
        Case 9
5081             ExpectBound 0, -1, -10.0#
5082             ExpectBound 1, -1, -15.0#
5083             ExpectBound 2, -1, 0.0#
5084             ExpectBound 0, 1, 10.0#
5085             ExpectBound 1, 1, 15.0#
5086             ExpectBound 2, 1, 10.0#
        Case 10
5088             ExpectBound 0, -1, -10.0#
5089             ExpectBound 1, -1, -15.0#
5090             ExpectBound 2, -1, 0.0#
5091             ExpectBound 0, 1, 10.0#
5092             ExpectBound 1, 1, 15.0#
5093             ExpectBound 2, 1, 10.0#
        Case 11
5095             ExpectVolume 5990.0#
5096             ExpectBound 0, -1, -10.0#
5097             ExpectBound 1, -1, -15.0#
5098             ExpectBound 2, -1, 0.0#
5099             ExpectBound 0, 1, 10.0#
5100             ExpectBound 1, 1, 15.0#
5101             ExpectBound 2, 1, 10.0#
        Case 12
5103             ExpectVolume 5977.5#
5104             ExpectBound 0, -1, -10.0#
5105             ExpectBound 1, -1, -15.0#
5106             ExpectBound 2, -1, 0.0#
5107             ExpectBound 0, 1, 10.0#
5108             ExpectBound 1, 1, 15.0#
5109             ExpectBound 2, 1, 10.0#
        Case 13
5111             ExpectVolume 5980.0#
5112             ExpectBound 0, -1, -10.0#
5113             ExpectBound 1, -1, -15.0#
5114             ExpectBound 2, -1, 0.0#
5115             ExpectBound 0, 1, 10.0#
5116             ExpectBound 1, 1, 15.0#
5117             ExpectBound 2, 1, 10.0#
        Case 14
5119             ExpectVolume 5980.0#
5120             ExpectBound 0, -1, -10.0#
5121             ExpectBound 1, -1, -15.0#
5122             ExpectBound 2, -1, 0.0#
5123             ExpectBound 0, 1, 10.0#
5124             ExpectBound 1, 1, 15.0#
5125             ExpectBound 2, 1, 10.0#
        Case 15
5127             ExpectVolume 5976.91#
5128             ExpectBound 0, -1, -10.0#
5129             ExpectBound 1, -1, -15.0#
5130             ExpectBound 2, -1, 0.0#
5131             ExpectBound 0, 1, 10.0#
5132             ExpectBound 1, 1, 15.0#
5133             ExpectBound 2, 1, 10.0#
        Case 16
5135             ExpectVolume 5976.91#
5136             ExpectBound 0, -1, -10.0#
5137             ExpectBound 1, -1, -15.0#
5138             ExpectBound 2, -1, 0.0#
5139             ExpectBound 0, 1, 10.0#
5140             ExpectBound 1, 1, 15.0#
5141             ExpectBound 2, 1, 10.0#
        Case 17
5143             ExpectVolume 2098.5#
5144             ExpectBound 0, -1, -10.0#
5145             ExpectBound 1, -1, -15.0#
5146             ExpectBound 2, -1, 0.0#
5147             ExpectBound 0, 1, 10.0#
5148             ExpectBound 1, 1, 15.0#
5149             ExpectBound 2, 1, 10.0#
        Case 18
5151             ExpectVolume 2672.0#
5152             ExpectBound 0, -1, -10.0#
5153             ExpectBound 1, -1, -15.0#
5154             ExpectBound 2, -1, 0.0#
5155             ExpectBound 0, 1, 10.0#
5156             ExpectBound 1, 1, 15.0#
5157             ExpectBound 2, 1, 10.0#
        Case 19
5159             ExpectVolume 11623.01#
5160             ExpectBound 0, -1, 0.0#
5161             ExpectBound 1, -1, 0.0#
5162             ExpectBound 2, -1, 0.0#
5163             ExpectBound 0, 1, 60.0#
5164             ExpectBound 1, 1, 40.0#
5165             ExpectBound 2, 1, 5.0#
        Case 20
5167             ExpectVolume 11497.35#
5168             ExpectBound 0, -1, 0.0#
5169             ExpectBound 1, -1, 0.0#
5170             ExpectBound 2, -1, 0.0#
5171             ExpectBound 0, 1, 60.0#
5172             ExpectBound 1, 1, 40.0#
5173             ExpectBound 2, 1, 5.0#
        Case 21
5175             ExpectVolume 13288.94#
5176             ExpectBound 0, -1, -30.0#
5177             ExpectBound 1, -1, -30.0#
5178             ExpectBound 2, -1, 0.0#
5179             ExpectBound 0, 1, 30.0#
5180             ExpectBound 1, 1, 30.0#
5181             ExpectBound 2, 1, 5.0#
        Case 22
5183             ExpectVolume 13006.19#
5184             ExpectBound 0, -1, -30.0#
5185             ExpectBound 1, -1, -30.0#
5186             ExpectBound 2, -1, 0.0#
5187             ExpectBound 0, 1, 30.0#
5188             ExpectBound 1, 1, 30.0#
5189             ExpectBound 2, 1, 5.0#
        Case 23
5191             ExpectVolume 6250.0#
5192             ExpectBound 0, -1, -10.0#
5193             ExpectBound 1, -1, -20.0#
5194             ExpectBound 2, -1, 0.0#
5195             ExpectBound 0, 1, 10.0#
5196             ExpectBound 1, 1, 20.0#
5197             ExpectBound 2, 1, 10.0#
        Case 24
5199             ExpectVolume 6300.0#
5200             ExpectBound 0, -1, -10.0#
5201             ExpectBound 1, -1, -20.0#
5202             ExpectBound 2, -1, 0.0#
5203             ExpectBound 0, 1, 10.0#
5204             ExpectBound 1, 1, 20.0#
5205             ExpectBound 2, 1, 10.0#
        Case 25
5207             ExpectVolume 825.71#
        Case 26
5209             ExpectVolume 1290.17#
        Case 27
5211             ExpectBound 0, -1, -10.0#
5212             ExpectBound 1, -1, -10.0#
5213             ExpectBound 2, -1, 0.0#
5214             ExpectBound 0, 1, 10.0#
5215             ExpectBound 1, 1, 10.0#
5216             ExpectBound 2, 1, 30.0#
        Case 28
5218             ExpectBound 0, -1, -10.0#
5219             ExpectBound 1, -1, -10.0#
5220             ExpectBound 2, -1, 0.0#
5221             ExpectBound 0, 1, 10.0#
5222             ExpectBound 1, 1, 10.0#
5223             ExpectBound 2, 1, 40.0#
        Case 29
5225             ExpectVolume 6000.0#
5226             ExpectSize 0, 20.0#
5227             ExpectSize 1, 30.0#
5228             ExpectSize 2, 10.0#
        Case 30
5230             ExpectVolume 9375.0#
5231             ExpectSize 0, 25.0#
5232             ExpectSize 1, 30.0#
5233             ExpectSize 2, 12.5#
        Case 31
5235             ExpectVolume 392.7#
5236             ExpectBound 0, -1, -5.0#
5237             ExpectBound 1, -1, -5.0#
5238             ExpectBound 2, -1, 15.0#
5239             ExpectBound 0, 1, 5.0#
5240             ExpectBound 1, 1, 5.0#
5241             ExpectBound 2, 1, 20.0#
        Case 32
5243             ExpectVolume 392.7#
5244             ExpectBound 0, -1, -5.0#
5245             ExpectBound 1, -1, -5.0#
5246             ExpectBound 2, -1, 20.0#
5247             ExpectBound 0, 1, 5.0#
5248             ExpectBound 1, 1, 5.0#
5249             ExpectBound 2, 1, 25.0#
        Case 33
5251             ExpectVolume 299.43#
        Case 34
5253             ExpectVolume 318.09#
        Case 35
5255             ExpectVolume 6000.0#
5256             ExpectBound 0, -1, -10.0#
5257             ExpectBound 1, -1, -15.0#
5258             ExpectBound 2, -1, 0.0#
5259             ExpectBound 0, 1, 10.0#
5260             ExpectBound 1, 1, 15.0#
5261             ExpectBound 2, 1, 10.0#
        Case 36
5263             ExpectVolume 6000.0#
5264             ExpectBound 0, -1, -10.0#
5265             ExpectBound 1, -1, -15.0#
5266             ExpectBound 2, -1, 0.0#
5267             ExpectBound 0, 1, 10.0#
5268             ExpectBound 1, 1, 15.0#
5269             ExpectBound 2, 1, 10.0#
        Case 37
5271             ExpectVolume 392.7#
5272             ExpectSize 0, 5.0#
5273             ExpectSize 1, 5.0#
5274             ExpectSize 2, 20.0#
        Case 38
5276             ExpectVolume 12000.0#
5277             ExpectBound 0, -1, 0.0#
5278             ExpectBound 1, -1, 0.0#
5279             ExpectBound 2, -1, 0.0#
5280             ExpectBound 0, 1, 100.0#
5281             ExpectBound 1, 1, 60.0#
5282             ExpectBound 2, 1, 2.0#
5283             ExpectSheet "bend_radius", 1.0#
5284             ExpectSheet "k_factor", 0.44#
5285             ExpectSheet "thickness", 2.0#
        Case 39
5287             ExpectVolume 15000.0#
5288             ExpectBound 0, -1, 0.0#
5289             ExpectBound 1, -1, 0.0#
5290             ExpectBound 2, -1, 0.0#
5291             ExpectBound 0, 1, 100.0#
5292             ExpectBound 1, 1, 60.0#
5293             ExpectBound 2, 1, 2.5#
5294             ExpectSheet "bend_radius", 1.0#
5295             ExpectSheet "k_factor", 0.44#
5296             ExpectSheet "thickness", 2.5#
        Case 40
5298             ExpectVolume 15428.32#
5299             ExpectBound 0, -1, 0.0#
5300             ExpectBound 1, -1, 0.0#
5301             ExpectBound 2, -1, 0.0#
5302             ExpectBound 0, 1, 100.0#
5303             ExpectBound 2, 1, 20.0#
5304             ExpectSheet "bend_radius", 1.0#
5305             ExpectSheet "k_factor", 0.44#
5306             ExpectSheet "thickness", 2.0#
        Case 41
5308             ExpectVolume 16428.32#
5309             ExpectBound 0, -1, 0.0#
5310             ExpectBound 1, -1, 0.0#
5311             ExpectBound 2, -1, 0.0#
5312             ExpectBound 0, 1, 100.0#
5313             ExpectBound 2, 1, 25.0#
5314             ExpectSheet "bend_radius", 1.0#
5315             ExpectSheet "k_factor", 0.44#
5316             ExpectSheet "thickness", 2.0#
        Case 42
5318             ExpectSheet "bend_radius", 1.0#
5319             ExpectSheet "k_factor", 0.44#
5320             ExpectSheet "thickness", 2.0#
        Case 43
5322             ExpectSheet "bend_radius", 1.0#
5323             ExpectSheet "k_factor", 0.44#
5324             ExpectSheet "thickness", 2.0#
        Case 44
5326             ExpectSheet "bend_radius", 1.0#
5327             ExpectSheet "k_factor", 0.44#
5328             ExpectSheet "thickness", 2.0#
        Case 45
5330             ExpectBound 0, -1, 0.0#
5331             ExpectBound 1, -1, 0.0#
5332             ExpectBound 2, -1, 0.0#
5333             ExpectBound 0, 1, 100.0#
5334             ExpectBound 2, 1, 20.0#
5335             ExpectSheet "bend_radius", 1.0#
5336             ExpectSheet "k_factor", 0.44#
5337             ExpectSheet "thickness", 2.0#
        Case 46
5339             ExpectBound 0, -1, 0.0#
5340             ExpectBound 1, -1, 0.0#
5341             ExpectBound 2, -1, 0.0#
5342             ExpectBound 0, 1, 100.0#
5343             ExpectBound 2, 1, 20.0#
5344             ExpectSheet "bend_radius", 1.0#
5345             ExpectSheet "k_factor", 0.44#
5346             ExpectSheet "thickness", 2.0#
        Case 47
5348             ExpectVolume 15428.32#
5349             ExpectBound 0, -1, 0.0#
5350             ExpectBound 1, -1, 0.0#
5351             ExpectBound 2, -1, 0.0#
5352             ExpectBound 0, 1, 100.0#
5353             ExpectBound 2, 1, 20.0#
5354             ExpectSheet "bend_radius", 1.0#
5355             ExpectSheet "k_factor", 0.44#
5356             ExpectSheet "thickness", 2.0#
        Case 49
5358             ExpectBound 0, -1, 0.0#
5359             ExpectBound 1, -1, 0.0#
5360             ExpectBound 2, -1, 0.0#
5361             ExpectBound 2, 1, 20.0#
5362             ExpectSheet "bend_radius", 1.0#
5363             ExpectSheet "k_factor", 0.44#
5364             ExpectSheet "thickness", 2.0#
        Case 50
5366             ExpectBound 0, -1, 0.0#
5367             ExpectBound 1, -1, 0.0#
5368             ExpectBound 2, -1, 0.0#
5369             ExpectBound 2, 1, 20.0#
5370             ExpectSheet "bend_radius", 1.0#
5371             ExpectSheet "k_factor", 0.44#
5372             ExpectSheet "thickness", 2.0#
        Case 51
5374             ExpectBound 0, -1, 0.0#
5375             ExpectBound 1, -1, 0.0#
5376             ExpectBound 2, -1, 0.0#
5377             ExpectBound 2, 1, 20.0#
5378             ExpectSheet "bend_radius", 1.0#
5379             ExpectSheet "k_factor", 0.44#
5380             ExpectSheet "thickness", 2.0#
        Case 52
5382             ExpectBound 0, -1, 0.0#
5383             ExpectBound 1, -1, 0.0#
5384             ExpectBound 2, -1, 0.0#
5385             ExpectBound 2, 1, 20.0#
5386             ExpectSheet "bend_radius", 1.0#
5387             ExpectSheet "k_factor", 0.44#
5388             ExpectSheet "thickness", 2.0#
        Case 53
5390             ExpectBound 0, -1, 0.0#
5391             ExpectBound 1, -1, 0.0#
5392             ExpectBound 2, -1, 0.0#
5393             ExpectBound 2, 1, 20.0#
5394             ExpectSheet "bend_radius", 1.0#
5395             ExpectSheet "k_factor", 0.44#
5396             ExpectSheet "thickness", 2.0#
        Case 54
5398             ExpectBound 0, -1, 0.0#
5399             ExpectBound 1, -1, 0.0#
5400             ExpectBound 2, -1, 0.0#
5401             ExpectBound 2, 1, 20.0#
5402             ExpectSheet "bend_radius", 1.0#
5403             ExpectSheet "k_factor", 0.44#
5404             ExpectSheet "thickness", 2.0#
        Case 55
5406             ExpectVolume 16970.8#
5407             ExpectSheet "bend_radius", 1.0#
5408             ExpectSheet "k_factor", 0.44#
5409             ExpectSheet "thickness", 2.0#
        Case 56
5411             ExpectVolume 17027.88#
5412             ExpectSheet "bend_radius", 1.0#
5413             ExpectSheet "k_factor", 0.44#
5414             ExpectSheet "thickness", 2.0#
        Case 60
5416             ExpectVolume 16970.8#
5417             ExpectSheet "bend_radius", 1.0#
5418             ExpectSheet "k_factor", 0.44#
5419             ExpectSheet "thickness", 2.0#
        Case 61
5421             ExpectSheet "bend_radius", 1.0#
5422             ExpectSheet "k_factor", 0.44#
5423             ExpectSheet "thickness", 2.0#
        Case 62
5425             ExpectBound 0, -1, 0.0#
5426             ExpectBound 1, -1, 0.0#
5427             ExpectBound 2, -1, 0.0#
5428             ExpectBound 2, 1, 20.0#
5429             ExpectSheet "bend_radius", 1.0#
5430             ExpectSheet "k_factor", 0.44#
5431             ExpectSheet "thickness", 2.0#
        Case 63
5433             ExpectVolume 15428.32#
5434             ExpectSheet "bend_radius", 1.0#
5435             ExpectSheet "k_factor", 0.44#
5436             ExpectSheet "thickness", 2.0#
        Case 64
5438             ExpectVolume 15428.32#
5439             ExpectSheet "bend_radius", 1.0#
5440             ExpectSheet "k_factor", 0.44#
5441             ExpectSheet "thickness", 2.0#
        Case 65
5443             ExpectVolume 15428.32#
5444             ExpectSheet "bend_radius", 1.0#
5445             ExpectSheet "k_factor", 0.44#
5446             ExpectSheet "thickness", 2.0#
        Case 66
5448             ExpectVolume 15428.32#
5449             ExpectSheet "bend_radius", 1.0#
5450             ExpectSheet "k_factor", 0.44#
5451             ExpectSheet "thickness", 2.0#
        Case 67
5453             ExpectVolume 11996.14#
5454             ExpectBound 0, -1, 0.0#
5455             ExpectBound 1, -1, 0.0#
5456             ExpectBound 2, -1, 0.0#
5457             ExpectBound 0, 1, 100.0#
5458             ExpectBound 1, 1, 60.0#
5459             ExpectBound 2, 1, 2.0#
5460             ExpectSheet "bend_radius", 1.0#
5461             ExpectSheet "k_factor", 0.44#
5462             ExpectSheet "thickness", 2.0#
        Case 68
5464             ExpectVolume 11989.27#
5465             ExpectBound 0, -1, 0.0#
5466             ExpectBound 1, -1, 0.0#
5467             ExpectBound 2, -1, 0.0#
5468             ExpectBound 0, 1, 100.0#
5469             ExpectBound 1, 1, 60.0#
5470             ExpectBound 2, 1, 2.0#
5471             ExpectSheet "bend_radius", 1.0#
5472             ExpectSheet "k_factor", 0.44#
5473             ExpectSheet "thickness", 2.0#
        Case 69
5475             ExpectVolume 11984.55#
5476             ExpectBound 0, -1, 0.0#
5477             ExpectBound 1, -1, 0.0#
5478             ExpectBound 2, -1, 0.0#
5479             ExpectBound 0, 1, 100.0#
5480             ExpectBound 1, 1, 60.0#
5481             ExpectBound 2, 1, 2.0#
5482             ExpectSheet "bend_radius", 1.0#
5483             ExpectSheet "k_factor", 0.44#
5484             ExpectSheet "thickness", 2.0#
        Case 70
5486             ExpectVolume 11943.45#
5487             ExpectBound 0, -1, 0.0#
5488             ExpectBound 1, -1, 0.0#
5489             ExpectBound 2, -1, 0.0#
5490             ExpectBound 0, 1, 100.0#
5491             ExpectBound 1, 1, 60.0#
5492             ExpectBound 2, 1, 2.0#
5493             ExpectSheet "bend_radius", 1.0#
5494             ExpectSheet "k_factor", 0.44#
5495             ExpectSheet "thickness", 2.0#
        Case 71
5497             ExpectVolume 11830.35#
5498             ExpectBound 0, -1, 0.0#
5499             ExpectBound 1, -1, 0.0#
5500             ExpectBound 2, -1, 0.0#
5501             ExpectBound 0, 1, 100.0#
5502             ExpectBound 1, 1, 60.0#
5503             ExpectBound 2, 1, 2.0#
5504             ExpectSheet "bend_radius", 1.0#
5505             ExpectSheet "k_factor", 0.44#
5506             ExpectSheet "thickness", 2.0#
        Case 72
5508             ExpectVolume 11660.71#
5509             ExpectBound 0, -1, 0.0#
5510             ExpectBound 1, -1, 0.0#
5511             ExpectBound 2, -1, 0.0#
5512             ExpectBound 0, 1, 100.0#
5513             ExpectBound 1, 1, 60.0#
5514             ExpectBound 2, 1, 2.0#
5515             ExpectSheet "bend_radius", 1.0#
5516             ExpectSheet "k_factor", 0.44#
5517             ExpectSheet "thickness", 2.0#
        Case 73
5519             ExpectVolume 11660.71#
5520             ExpectBound 0, -1, 0.0#
5521             ExpectBound 1, -1, 0.0#
5522             ExpectBound 2, -1, 0.0#
5523             ExpectBound 0, 1, 100.0#
5524             ExpectBound 1, 1, 60.0#
5525             ExpectBound 2, 1, 2.0#
5526             ExpectSheet "bend_radius", 1.0#
5527             ExpectSheet "k_factor", 0.44#
5528             ExpectSheet "thickness", 2.0#
        Case 97
5530             ExpectVolume 792.06#
5531             ExpectBound 0, -1, -11.0#
5532             ExpectBound 1, -1, -0.997#
5533             ExpectBound 2, -1, -11.0#
5534             ExpectBound 0, 1, 11.0#
5535             ExpectBound 1, 1, 20.997#
5536             ExpectBound 2, 1, 11.0#
        Case 98
5538             ExpectVolume 792.06#
5539             ExpectBound 0, -1, -11.0#
5540             ExpectBound 1, -1, -20.997#
5541             ExpectBound 2, -1, -11.0#
5542             ExpectBound 0, 1, 11.0#
5543             ExpectBound 1, 1, 0.997#
5544             ExpectBound 2, 1, 11.0#
        Case 99
5546             ExpectVolume 792.06#
5547             ExpectBound 0, -1, -11.0#
5548             ExpectBound 1, -1, -0.997#
5549             ExpectBound 2, -1, -11.0#
5550             ExpectBound 0, 1, 11.0#
5551             ExpectBound 1, 1, 20.997#
5552             ExpectBound 2, 1, 11.0#
        Case 100
5554             ExpectVolume 792.06#
5555             ExpectBound 0, -1, -11.0#
5556             ExpectBound 1, -1, -0.997#
5557             ExpectBound 2, -1, -11.0#
5558             ExpectBound 0, 1, 11.0#
5559             ExpectBound 1, 1, 20.997#
5560             ExpectBound 2, 1, 11.0#
        Case 101
5562             ExpectVolume 792.06#
5563             ExpectBound 0, -1, -11.0#
5564             ExpectBound 1, -1, -0.997#
5565             ExpectBound 2, -1, -11.0#
5566             ExpectBound 0, 1, 11.0#
5567             ExpectBound 1, 1, 20.997#
5568             ExpectBound 2, 1, 11.0#
        Case 102
5570             ExpectVolume 1580.51#
5571             ExpectBound 1, -1, -1.0#
5572             ExpectBound 1, 1, 1.0#
5573             ExpectSize 0, 59.512#
5574             ExpectSize 1, 2.0#
5575             ExpectSize 2, 57.023#
        Case 103
5577             ExpectBound 1, -1, -0.997#
5578             ExpectBound 1, 1, 20.998#
5579             ExpectSize 0, 28.612#
5580             ExpectSize 1, 21.995#
5581             ExpectSize 2, 28.173#
        Case 104
5583             ExpectBound 0, -1, -11.0#
5584             ExpectBound 1, -1, -0.997#
5585             ExpectBound 2, -1, -11.0#
5586             ExpectBound 0, 1, 11.0#
5587             ExpectBound 2, 1, 11.0#
        Case 105
5589             ExpectVolume 9608.63#
5590             ExpectBound 0, -1, 0.0#
5591             ExpectBound 1, -1, 0.0#
5592             ExpectBound 2, -1, 0.0#
5593             ExpectBound 0, 1, 40.0#
5594             ExpectBound 1, 1, 30.0#
5595             ExpectBound 2, 1, 30.0#
    End Select
5597     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5601     Select Case index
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
5628     Select Case index
        Case 9
5630             If number = 1 Then CandidateName = "fillet3-edge-only-var-flag"
5631             If number = 2 Then CandidateName = "fillet3-edge-zero-arrays"
5632             If number = 3 Then CandidateName = "fillet3-control-points-mark256"
5633             If number = 4 Then CandidateName = "createfeature-vertex-radii"
        Case 10
5635             If number = 1 Then CandidateName = "fillet3-edge-only-var-flag"
5636             If number = 2 Then CandidateName = "fillet3-edge-zero-arrays"
5637             If number = 3 Then CandidateName = "fillet3-control-points-mark256"
5638             If number = 4 Then CandidateName = "createfeature-vertex-radii"
        Case 49
5640             If number = 1 Then CandidateName = "length-less-thickness"
5641             If number = 2 Then CandidateName = "profile-less-thickness"
5642             If number = 3 Then CandidateName = "offset-less-thickness"
5643             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5645             If number = 1 Then CandidateName = "length-less-thickness"
5646             If number = 2 Then CandidateName = "profile-less-thickness"
5647             If number = 3 Then CandidateName = "offset-less-thickness"
5648             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5650             If number = 1 Then CandidateName = "length-less-thickness"
5651             If number = 2 Then CandidateName = "profile-less-thickness"
5652             If number = 3 Then CandidateName = "offset-less-thickness"
5653             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5655             If number = 1 Then CandidateName = "length-less-thickness"
5656             If number = 2 Then CandidateName = "profile-less-thickness"
5657             If number = 3 Then CandidateName = "offset-less-thickness"
5658             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5660             If number = 1 Then CandidateName = "length-less-thickness"
5661             If number = 2 Then CandidateName = "profile-less-thickness"
5662             If number = 3 Then CandidateName = "offset-less-thickness"
5663             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5665             If number = 1 Then CandidateName = "length-less-thickness"
5666             If number = 2 Then CandidateName = "profile-less-thickness"
5667             If number = 3 Then CandidateName = "offset-less-thickness"
5668             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5670             If number = 1 Then CandidateName = "reverse-false"
5671             If number = 2 Then CandidateName = "reverse-true"
5672             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5673             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5675             If number = 1 Then CandidateName = "reverse-false"
5676             If number = 2 Then CandidateName = "reverse-true"
5677             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5678             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5680             If number = 1 Then CandidateName = "reverse-false"
5681             If number = 2 Then CandidateName = "reverse-true"
5682             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5683             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5685             If number = 1 Then CandidateName = "reverse-false"
5686             If number = 2 Then CandidateName = "reverse-true"
5687             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5688             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5690             If number = 1 Then CandidateName = "length-less-thickness"
5691             If number = 2 Then CandidateName = "profile-less-thickness"
5692             If number = 3 Then CandidateName = "offset-less-thickness"
5693             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5695             If number = 1 Then CandidateName = "edge-distance-align1"
5696             If number = 2 Then CandidateName = "edge-distance-align2"
5697             If number = 3 Then CandidateName = "face-distance-align1"
5698             If number = 4 Then CandidateName = "face-distance-align2"
5699             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5701             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5702             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5703             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5704             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5705             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5706             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5707             If number = 7 Then CandidateName = "edge-start-vertex"
5708             If number = 8 Then CandidateName = "curve-start-vertex"
5709             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 98
5711             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5712             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5713             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5714             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5715             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5716             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5717             If number = 7 Then CandidateName = "edge-start-vertex"
5718             If number = 8 Then CandidateName = "curve-start-vertex"
5719             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5721             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5722             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5723             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5724             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5725             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5726             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5727             If number = 7 Then CandidateName = "edge-start-vertex"
5728             If number = 8 Then CandidateName = "curve-start-vertex"
5729             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5731             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5732             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5733             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5734             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5735             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5736             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5737             If number = 7 Then CandidateName = "edge-start-vertex"
5738             If number = 8 Then CandidateName = "curve-start-vertex"
5739             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5741             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5742             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5743             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5744             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5745             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5746             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5747             If number = 7 Then CandidateName = "edge-start-vertex"
5748             If number = 8 Then CandidateName = "curve-start-vertex"
5749             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5751             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5752             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5753             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5754             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5755             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5756             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5757             If number = 7 Then CandidateName = "edge-start-vertex"
5758             If number = 8 Then CandidateName = "curve-start-vertex"
5759             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5761             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5762             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5763             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5764             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5765             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5766             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5767             If number = 7 Then CandidateName = "edge-start-vertex"
5768             If number = 8 Then CandidateName = "curve-start-vertex"
5769             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5771             If number = 1 Then CandidateName = "segments-only-height-pitch"
5772             If number = 2 Then CandidateName = "first-pitch-before-insert"
5773             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5778     Select Case index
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
5890     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5894     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5900     Select Case index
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
5976             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5977             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5979             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5980             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5982             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5983             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5985             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5986             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5988             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5989             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5991             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5992             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5994             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5995             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5997             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5998             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
6000             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6001             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
6003             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6004             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
6006             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6007             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
6009             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6010             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
6012             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
6013             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
6015             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6016             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
6018             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6019             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
6021             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6022             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
6024             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6025             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
6027             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6028             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
6030             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6031             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
6033             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6034             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
6036             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6037             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
6039             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6040             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6042             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6043             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
6054             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6059     Select Case index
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
6092     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6095     doc.ClearSelection2 True
6096     StartSketch "XY", Nothing, 0.0#
6097     p = LocalPoint(0.0#, 0.0#, 0.0#)
6098     q = p
6099     p(0) = p(0) - 0.01#
6100     p(1) = p(1) - 0.015#
6101     q(0) = q(0) + 0.01#
6102     q(1) = q(1) + 0.015#
6103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6104     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6106     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6107     EndEntity
6108     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6109     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6110     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6112     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6114     doc.SketchManager.InsertSketch True
6115     Set feature = NewestFeature()
6116     Remember "0", feature
6117     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6120     doc.ClearSelection2 True
6121     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6123     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6125     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6126     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6134     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6137     doc.ClearSelection2 True
6138     StartSketch "XY", Nothing, 0.0#
6139     p = LocalPoint(0.0#, 0.0#, 0.0#)
6140     q = p
6141     p(0) = p(0) - 0.01#
6142     p(1) = p(1) - 0.015#
6143     q(0) = q(0) + 0.01#
6144     q(1) = q(1) + 0.015#
6145     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6146     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6148     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6149     EndEntity
6150     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6151     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6152     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6154     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6156     doc.SketchManager.InsertSketch True
6157     Set feature = NewestFeature()
6158     Remember "0", feature
6159     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6162     doc.ClearSelection2 True
6163     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6165     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6167     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6168     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6177     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6180     doc.ClearSelection2 True
6181     StartSketch "XZ", Nothing, 0.0#
6182     p = LocalPoint(0.02#, 0.0#, 0.0#)
6183     q = LocalPoint(0.03#, 0.0#, 0.04#)
6184     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6185     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6187     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6188     EndEntity
6189     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6190     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6191     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6195     doc.SketchManager.InsertSketch True
6196     Set feature = NewestFeature()
6197     Remember "0", feature
6198     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6201     doc.ClearSelection2 True
6202     Set feature = Ref("last")
6203     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6207     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6209     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6211     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6212     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6221     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6224     doc.ClearSelection2 True
6225     StartSketch "XZ", Nothing, 0.0#
6226     p = LocalPoint(0.02#, 0.0#, 0.0#)
6227     q = LocalPoint(0.03#, 0.0#, 0.04#)
6228     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6229     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6231     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6232     EndEntity
6233     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6234     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6235     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6237     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6239     doc.SketchManager.InsertSketch True
6240     Set feature = NewestFeature()
6241     Remember "0", feature
6242     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6245     doc.ClearSelection2 True
6246     Set feature = Ref("last")
6247     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6249     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6251     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6253     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6255     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6256     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6265     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6268     doc.ClearSelection2 True
6269     StartSketch "XY", Nothing, 0.0#
6270     p = LocalPoint(0.0#, 0.0#, 0.0#)
6271     q = p
6272     p(0) = p(0) - 0.01#
6273     p(1) = p(1) - 0.015#
6274     q(0) = q(0) + 0.01#
6275     q(1) = q(1) + 0.015#
6276     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6277     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6279     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6280     EndEntity
6281     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6282     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6283     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6285     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6287     doc.SketchManager.InsertSketch True
6288     Set feature = NewestFeature()
6289     Remember "0", feature
6290     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6293     doc.ClearSelection2 True
6294     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6296     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6298     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6299     Remember "1", feature
6300     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6303     doc.ClearSelection2 True
6304     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6305     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6307     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6308     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6317     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6320     doc.ClearSelection2 True
6321     StartSketch "XY", Nothing, 0.0#
6322     p = LocalPoint(0.0#, 0.0#, 0.0#)
6323     q = p
6324     p(0) = p(0) - 0.01#
6325     p(1) = p(1) - 0.015#
6326     q(0) = q(0) + 0.01#
6327     q(1) = q(1) + 0.015#
6328     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6329     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6331     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6332     EndEntity
6333     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6334     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6335     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6339     doc.SketchManager.InsertSketch True
6340     Set feature = NewestFeature()
6341     Remember "0", feature
6342     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6345     doc.ClearSelection2 True
6346     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6348     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6350     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6351     Remember "1", feature
6352     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6355     doc.ClearSelection2 True
6356     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6357     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6359     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6360     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6368     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6371     doc.ClearSelection2 True
6372     StartSketch "XY", Nothing, 0.0#
6373     p = LocalPoint(0.0#, 0.0#, 0.0#)
6374     q = p
6375     p(0) = p(0) - 0.01#
6376     p(1) = p(1) - 0.015#
6377     q(0) = q(0) + 0.01#
6378     q(1) = q(1) + 0.015#
6379     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6380     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6382     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6383     EndEntity
6384     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6385     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6386     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6388     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6390     doc.SketchManager.InsertSketch True
6391     Set feature = NewestFeature()
6392     Remember "0", feature
6393     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6396     doc.ClearSelection2 True
6397     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6399     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6401     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6402     Remember "1", feature
6403     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6406     doc.ClearSelection2 True
6407     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6409     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6410     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6411     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6419     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6422     doc.ClearSelection2 True
6423     StartSketch "XY", Nothing, 0.0#
6424     p = LocalPoint(0.0#, 0.0#, 0.0#)
6425     q = p
6426     p(0) = p(0) - 0.01#
6427     p(1) = p(1) - 0.015#
6428     q(0) = q(0) + 0.01#
6429     q(1) = q(1) + 0.015#
6430     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6431     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6433     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6434     EndEntity
6435     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6436     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6437     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6439     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6441     doc.SketchManager.InsertSketch True
6442     Set feature = NewestFeature()
6443     Remember "0", feature
6444     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6447     doc.ClearSelection2 True
6448     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6450     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6452     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6453     Remember "1", feature
6454     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6457     doc.ClearSelection2 True
6458     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6460     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6461     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6462     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6470     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6473     doc.ClearSelection2 True
6474     StartSketch "XY", Nothing, 0.0#
6475     p = LocalPoint(0.0#, 0.0#, 0.0#)
6476     q = p
6477     p(0) = p(0) - 0.01#
6478     p(1) = p(1) - 0.015#
6479     q(0) = q(0) + 0.01#
6480     q(1) = q(1) + 0.015#
6481     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6482     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6484     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6485     EndEntity
6486     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6487     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6488     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6490     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6492     doc.SketchManager.InsertSketch True
6493     Set feature = NewestFeature()
6494     Remember "0", feature
6495     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6498     doc.ClearSelection2 True
6499     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6501     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6503     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6504     Remember "1", feature
6505     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6508     doc.ClearSelection2 True
6509     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6510     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6512     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6513     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6514     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6524     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6527     doc.ClearSelection2 True
6528     StartSketch "XY", Nothing, 0.0#
6529     p = LocalPoint(0.0#, 0.0#, 0.0#)
6530     q = p
6531     p(0) = p(0) - 0.01#
6532     p(1) = p(1) - 0.015#
6533     q(0) = q(0) + 0.01#
6534     q(1) = q(1) + 0.015#
6535     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6536     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6538     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6539     EndEntity
6540     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6541     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6542     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6544     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6546     doc.SketchManager.InsertSketch True
6547     Set feature = NewestFeature()
6548     Remember "0", feature
6549     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6552     doc.ClearSelection2 True
6553     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6555     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6557     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6558     Remember "1", feature
6559     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6562     doc.ClearSelection2 True
6563     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6564     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6565     If Not IsFilletCandidate(probeCandidate) Then
6566         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6567         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6569         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6570         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6571         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6573         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6575     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6576     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6586     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6589     doc.ClearSelection2 True
6590     StartSketch "XY", Nothing, 0.0#
6591     p = LocalPoint(0.0#, 0.0#, 0.0#)
6592     q = p
6593     p(0) = p(0) - 0.01#
6594     p(1) = p(1) - 0.015#
6595     q(0) = q(0) + 0.01#
6596     q(1) = q(1) + 0.015#
6597     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6598     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6600     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6601     EndEntity
6602     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6603     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6604     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6606     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6608     doc.SketchManager.InsertSketch True
6609     Set feature = NewestFeature()
6610     Remember "0", feature
6611     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6614     doc.ClearSelection2 True
6615     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6617     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6619     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6620     Remember "1", feature
6621     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6624     doc.ClearSelection2 True
6625     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6626     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6627     If Not IsFilletCandidate(probeCandidate) Then
6628         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6629         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6631         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6632         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6633         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6635         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6637     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6638     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6646     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6649     doc.ClearSelection2 True
6650     StartSketch "XY", Nothing, 0.0#
6651     p = LocalPoint(0.0#, 0.0#, 0.0#)
6652     q = p
6653     p(0) = p(0) - 0.01#
6654     p(1) = p(1) - 0.015#
6655     q(0) = q(0) + 0.01#
6656     q(1) = q(1) + 0.015#
6657     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6658     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6660     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6661     EndEntity
6662     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6663     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6664     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6666     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6668     doc.SketchManager.InsertSketch True
6669     Set feature = NewestFeature()
6670     Remember "0", feature
6671     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6674     doc.ClearSelection2 True
6675     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6677     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6679     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6680     Remember "1", feature
6681     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6684     doc.ClearSelection2 True
6685     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6687     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6688     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6689     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6697     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6700     doc.ClearSelection2 True
6701     StartSketch "XY", Nothing, 0.0#
6702     p = LocalPoint(0.0#, 0.0#, 0.0#)
6703     q = p
6704     p(0) = p(0) - 0.01#
6705     p(1) = p(1) - 0.015#
6706     q(0) = q(0) + 0.01#
6707     q(1) = q(1) + 0.015#
6708     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6709     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6711     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6712     EndEntity
6713     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6714     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6715     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6717     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6719     doc.SketchManager.InsertSketch True
6720     Set feature = NewestFeature()
6721     Remember "0", feature
6722     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6725     doc.ClearSelection2 True
6726     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6728     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6730     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6731     Remember "1", feature
6732     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6733     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6735     doc.ClearSelection2 True
6736     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6738     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6739     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6740     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6748     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6751     doc.ClearSelection2 True
6752     StartSketch "XY", Nothing, 0.0#
6753     p = LocalPoint(0.0#, 0.0#, 0.0#)
6754     q = p
6755     p(0) = p(0) - 0.01#
6756     p(1) = p(1) - 0.015#
6757     q(0) = q(0) + 0.01#
6758     q(1) = q(1) + 0.015#
6759     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6760     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6762     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6763     EndEntity
6764     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6765     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6766     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6768     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6770     doc.SketchManager.InsertSketch True
6771     Set feature = NewestFeature()
6772     Remember "0", feature
6773     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6776     doc.ClearSelection2 True
6777     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6779     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6781     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6782     Remember "1", feature
6783     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6786     doc.ClearSelection2 True
6787     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6788     If swMajor >= 34 Then
6789         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6791         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6794         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6796     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6797     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6805     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6808     doc.ClearSelection2 True
6809     StartSketch "XY", Nothing, 0.0#
6810     p = LocalPoint(0.0#, 0.0#, 0.0#)
6811     q = p
6812     p(0) = p(0) - 0.01#
6813     p(1) = p(1) - 0.015#
6814     q(0) = q(0) + 0.01#
6815     q(1) = q(1) + 0.015#
6816     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6817     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6819     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6820     EndEntity
6821     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6822     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6823     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6827     doc.SketchManager.InsertSketch True
6828     Set feature = NewestFeature()
6829     Remember "0", feature
6830     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6833     doc.ClearSelection2 True
6834     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6836     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6838     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6839     Remember "1", feature
6840     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6843     doc.ClearSelection2 True
6844     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6845     If swMajor >= 34 Then
6846         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6848         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6851         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6853     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6854     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6862     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6865     doc.ClearSelection2 True
6866     StartSketch "XY", Nothing, 0.0#
6867     p = LocalPoint(0.0#, 0.0#, 0.0#)
6868     q = p
6869     p(0) = p(0) - 0.01#
6870     p(1) = p(1) - 0.015#
6871     q(0) = q(0) + 0.01#
6872     q(1) = q(1) + 0.015#
6873     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6874     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6876     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6877     EndEntity
6878     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6879     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6880     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6882     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6884     doc.SketchManager.InsertSketch True
6885     Set feature = NewestFeature()
6886     Remember "0", feature
6887     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6890     doc.ClearSelection2 True
6891     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6893     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6895     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6896     Remember "1", feature
6897     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6900     doc.ClearSelection2 True
6901     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6902     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6903     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6911     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6914     doc.ClearSelection2 True
6915     StartSketch "XY", Nothing, 0.0#
6916     p = LocalPoint(0.0#, 0.0#, 0.0#)
6917     q = p
6918     p(0) = p(0) - 0.01#
6919     p(1) = p(1) - 0.015#
6920     q(0) = q(0) + 0.01#
6921     q(1) = q(1) + 0.015#
6922     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6923     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6925     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6926     EndEntity
6927     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6928     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6929     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6931     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6933     doc.SketchManager.InsertSketch True
6934     Set feature = NewestFeature()
6935     Remember "0", feature
6936     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6939     doc.ClearSelection2 True
6940     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6942     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6944     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6945     Remember "1", feature
6946     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6949     doc.ClearSelection2 True
6950     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6951     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6952     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6960     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6963     doc.ClearSelection2 True
6964     StartSketch "XY", Nothing, 0.0#
6965     p = LocalPoint(0.0#, 0.0#, 0.0#)
6966     q = p
6967     p(0) = p(0) - 0.01#
6968     p(1) = p(1) - 0.015#
6969     q(0) = q(0) + 0.01#
6970     q(1) = q(1) + 0.015#
6971     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6972     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6974     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6975     EndEntity
6976     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6977     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6978     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6980     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6982     doc.SketchManager.InsertSketch True
6983     Set feature = NewestFeature()
6984     Remember "0", feature
6985     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6988     doc.ClearSelection2 True
6989     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6991     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6993     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6994     Remember "1", feature
6995     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6998     doc.ClearSelection2 True
6999     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7001     doc.InsertFeatureShell 0.0015#, False
7002     Set feature = NewestFeature()
7003     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7005     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7006     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7014     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7017     doc.ClearSelection2 True
7018     StartSketch "XY", Nothing, 0.0#
7019     p = LocalPoint(0.0#, 0.0#, 0.0#)
7020     q = p
7021     p(0) = p(0) - 0.01#
7022     p(1) = p(1) - 0.015#
7023     q(0) = q(0) + 0.01#
7024     q(1) = q(1) + 0.015#
7025     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7026     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7028     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7029     EndEntity
7030     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7031     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7032     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7034     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7036     doc.SketchManager.InsertSketch True
7037     Set feature = NewestFeature()
7038     Remember "0", feature
7039     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7042     doc.ClearSelection2 True
7043     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7045     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7047     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7048     Remember "1", feature
7049     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7050     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7052     doc.ClearSelection2 True
7053     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7055     doc.InsertFeatureShell 0.002#, False
7056     Set feature = NewestFeature()
7057     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7059     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7060     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7071     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7074     doc.ClearSelection2 True
7075     StartSketch "XY", Nothing, 0.0#
7076     p = LocalPoint(0.0#, 0.0#, 0.0#)
7077     q = LocalPoint(0.06#, 0.04#, 0.0#)
7078     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7079     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7081     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7082     EndEntity
7083     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7084     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7085     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7087     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7089     doc.SketchManager.InsertSketch True
7090     Set feature = NewestFeature()
7091     Remember "0", feature
7092     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7095     doc.ClearSelection2 True
7096     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7098     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7100     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7101     Remember "1", feature
7102     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7105     doc.ClearSelection2 True
7106     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7107     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7109     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7110     Remember "hole", feature
7111     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7114     doc.ClearSelection2 True
7115     Set axis1 = WorldAxis(1, 0, 0)
7116     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7118     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7120     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7122     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7123     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7125     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7127     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7128     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7139     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7142     doc.ClearSelection2 True
7143     StartSketch "XY", Nothing, 0.0#
7144     p = LocalPoint(0.0#, 0.0#, 0.0#)
7145     q = LocalPoint(0.06#, 0.04#, 0.0#)
7146     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7147     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7149     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7150     EndEntity
7151     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7152     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7153     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7155     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7157     doc.SketchManager.InsertSketch True
7158     Set feature = NewestFeature()
7159     Remember "0", feature
7160     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7163     doc.ClearSelection2 True
7164     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7166     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7168     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7169     Remember "1", feature
7170     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7175     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7177     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7178     Remember "hole", feature
7179     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7182     doc.ClearSelection2 True
7183     Set axis1 = WorldAxis(1, 0, 0)
7184     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7186     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7188     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7190     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7191     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7193     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7195     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7196     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7205     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     StartSketch "XY", Nothing, 0.0#
7210     p = LocalPoint(0.0#, 0.0#, 0.0#)
7211     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7212     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7214     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7215     EndEntity
7216     Require segment, "Sketch entity creation failed"
7217     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7219     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7221     doc.SketchManager.InsertSketch True
7222     Set feature = NewestFeature()
7223     Remember "0", feature
7224     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7227     doc.ClearSelection2 True
7228     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7230     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7232     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7233     Remember "1", feature
7234     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7237     doc.ClearSelection2 True
7238     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7239     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7241     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7242     Remember "hole", feature
7243     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7246     doc.ClearSelection2 True
7247     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7249     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7251     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7252     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7254     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7256     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7257     Remember "3", feature
End Sub

Private Sub Build22()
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
7272     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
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
7304     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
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
7317     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7318     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7326     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7329     doc.ClearSelection2 True
7330     StartSketch "XY", Nothing, 0.0#
7331     p = LocalPoint(0.0#, 0.0#, 0.0#)
7332     q = p
7333     p(0) = p(0) - 0.01#
7334     p(1) = p(1) - 0.015#
7335     q(0) = q(0) + 0.01#
7336     q(1) = q(1) + 0.015#
7337     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7338     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7340     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7341     EndEntity
7342     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7343     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7344     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7348     doc.SketchManager.InsertSketch True
7349     Set feature = NewestFeature()
7350     Remember "0", feature
7351     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7354     doc.ClearSelection2 True
7355     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7357     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7359     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7360     Remember "1", feature
7361     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7364     doc.ClearSelection2 True
7365     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7366     p = LocalPoint(0.0#, 0.015#, 0.005#)
7367     q = p
7368     p(0) = p(0) - 0.0025#
7369     p(1) = p(1) - 0.0025#
7370     q(0) = q(0) + 0.0025#
7371     q(1) = q(1) + 0.0025#
7372     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7373     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7375     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7376     EndEntity
7377     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7378     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7379     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7381     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7383     doc.SketchManager.InsertSketch True
7384     Set feature = NewestFeature()
7385     Remember "boss_profile", feature
7386     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7389     doc.ClearSelection2 True
7390     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7392     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7394     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7395     Remember "boss", feature
7396     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7399     doc.ClearSelection2 True
7400     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7402     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7404     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7405     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7407     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7409     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7410     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7418     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7421     doc.ClearSelection2 True
7422     StartSketch "XY", Nothing, 0.0#
7423     p = LocalPoint(0.0#, 0.0#, 0.0#)
7424     q = p
7425     p(0) = p(0) - 0.01#
7426     p(1) = p(1) - 0.015#
7427     q(0) = q(0) + 0.01#
7428     q(1) = q(1) + 0.015#
7429     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7430     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7432     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7433     EndEntity
7434     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7435     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7436     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7438     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7440     doc.SketchManager.InsertSketch True
7441     Set feature = NewestFeature()
7442     Remember "0", feature
7443     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7446     doc.ClearSelection2 True
7447     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7449     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7451     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7452     Remember "1", feature
7453     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7456     doc.ClearSelection2 True
7457     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7458     p = LocalPoint(0.0#, 0.015#, 0.005#)
7459     q = p
7460     p(0) = p(0) - 0.003#
7461     p(1) = p(1) - 0.0025#
7462     q(0) = q(0) + 0.003#
7463     q(1) = q(1) + 0.0025#
7464     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7465     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7467     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7468     EndEntity
7469     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7470     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7471     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7473     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7475     doc.SketchManager.InsertSketch True
7476     Set feature = NewestFeature()
7477     Remember "boss_profile", feature
7478     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7481     doc.ClearSelection2 True
7482     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7484     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7486     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7487     Remember "boss", feature
7488     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7491     doc.ClearSelection2 True
7492     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7496     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7497     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7499     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7501     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7502     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7511     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7514     doc.ClearSelection2 True
7515     StartSketch "XY", Nothing, 0.0#
7516     p = LocalPoint(0.0#, 0.0#, 0.0#)
7517     q = LocalPoint(0.03#, 0.0#, 0.0#)
7518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7519     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7521     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7522     EndEntity
7523     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7525     segment.ConstructionGeometry = False
7526     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7527     p = LocalPoint(0.03#, 0.0#, 0.0#)
7528     q = LocalPoint(0.04#, 0.01#, 0.0#)
7529     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7530     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7531     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7533     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7534     EndEntity
7535     Require segment, "Sketch entity creation failed"
7536     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7537     p = LocalPoint(0.04#, 0.01#, 0.0#)
7538     q = LocalPoint(0.04#, 0.03#, 0.0#)
7539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7540     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7542     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7543     EndEntity
7544     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7546     segment.ConstructionGeometry = False
7547     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7549     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7551     doc.SketchManager.InsertSketch True
7552     Set feature = NewestFeature()
7553     Remember "path", feature
7554     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7557     doc.ClearSelection2 True
7558     StartSketch "YZ", Nothing, 0.0#
7559     p = LocalPoint(0.0#, 0.0#, 0.0#)
7560     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7561     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7563     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7564     EndEntity
7565     Require segment, "Sketch entity creation failed"
7566     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7570     doc.SketchManager.InsertSketch True
7571     Set feature = NewestFeature()
7572     Remember "profile", feature
7573     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7576     doc.ClearSelection2 True
7577     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7579     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7580     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7582     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7584     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7585     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7594     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7597     doc.ClearSelection2 True
7598     StartSketch "XY", Nothing, 0.0#
7599     p = LocalPoint(0.0#, 0.0#, 0.0#)
7600     q = LocalPoint(0.03#, 0.0#, 0.0#)
7601     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7602     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7604     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7605     EndEntity
7606     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7608     segment.ConstructionGeometry = False
7609     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7610     p = LocalPoint(0.03#, 0.0#, 0.0#)
7611     q = LocalPoint(0.04#, 0.01#, 0.0#)
7612     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7613     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7614     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7616     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7617     EndEntity
7618     Require segment, "Sketch entity creation failed"
7619     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7620     p = LocalPoint(0.04#, 0.01#, 0.0#)
7621     q = LocalPoint(0.04#, 0.03#, 0.0#)
7622     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7623     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7625     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7626     EndEntity
7627     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7629     segment.ConstructionGeometry = False
7630     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7632     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7634     doc.SketchManager.InsertSketch True
7635     Set feature = NewestFeature()
7636     Remember "path", feature
7637     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7640     doc.ClearSelection2 True
7641     StartSketch "YZ", Nothing, 0.0#
7642     p = LocalPoint(0.0#, 0.0#, 0.0#)
7643     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7644     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7646     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7647     EndEntity
7648     Require segment, "Sketch entity creation failed"
7649     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7651     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7653     doc.SketchManager.InsertSketch True
7654     Set feature = NewestFeature()
7655     Remember "profile", feature
7656     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7659     doc.ClearSelection2 True
7660     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7662     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7663     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7665     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7667     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7668     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7677     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7680     doc.ClearSelection2 True
7681     StartSketch "XY", Nothing, 0.0#
7682     p = LocalPoint(0.0#, 0.0#, 0.0#)
7683     q = p
7684     p(0) = p(0) - 0.01#
7685     p(1) = p(1) - 0.01#
7686     q(0) = q(0) + 0.01#
7687     q(1) = q(1) + 0.01#
7688     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7689     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7691     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7692     EndEntity
7693     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7694     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7695     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7697     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7699     doc.SketchManager.InsertSketch True
7700     Set feature = NewestFeature()
7701     Remember "bottom", feature
7702     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7705     doc.ClearSelection2 True
7706     StartSketch "XY", Nothing, 0.03#
7707     p = LocalPoint(0.0#, 0.0#, 0.03#)
7708     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7709     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7711     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7712     EndEntity
7713     Require segment, "Sketch entity creation failed"
7714     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7716     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7718     doc.SketchManager.InsertSketch True
7719     Set feature = NewestFeature()
7720     Remember "top", feature
7721     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7724     doc.ClearSelection2 True
7725     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7727     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7728     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7730     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7732     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7733     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7742     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7745     doc.ClearSelection2 True
7746     StartSketch "XY", Nothing, 0.0#
7747     p = LocalPoint(0.0#, 0.0#, 0.0#)
7748     q = p
7749     p(0) = p(0) - 0.01#
7750     p(1) = p(1) - 0.01#
7751     q(0) = q(0) + 0.01#
7752     q(1) = q(1) + 0.01#
7753     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7754     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7756     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7757     EndEntity
7758     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7759     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7760     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7762     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7764     doc.SketchManager.InsertSketch True
7765     Set feature = NewestFeature()
7766     Remember "bottom", feature
7767     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7770     doc.ClearSelection2 True
7771     StartSketch "XY", Nothing, 0.04#
7772     p = LocalPoint(0.0#, 0.0#, 0.04#)
7773     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7774     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7776     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7777     EndEntity
7778     Require segment, "Sketch entity creation failed"
7779     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7781     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7783     doc.SketchManager.InsertSketch True
7784     Set feature = NewestFeature()
7785     Remember "top", feature
7786     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7789     doc.ClearSelection2 True
7790     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7792     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7793     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7795     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7797     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7798     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7807     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7810     doc.ClearSelection2 True
7811     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7813     Set feature = doc.FirstFeature()
7814     Remember "0", feature
7815     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7818     doc.ClearSelection2 True
7819     StartSketch "XY", Nothing, 0.0#
7820     p = LocalPoint(0.0#, 0.0#, 0.0#)
7821     q = p
7822     p(0) = p(0) - 0.01#
7823     p(1) = p(1) - 0.015#
7824     q(0) = q(0) + 0.01#
7825     q(1) = q(1) + 0.015#
7826     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7827     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7829     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7830     EndEntity
7831     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7832     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7833     Set widthDimension = lastDimension
7834     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7836     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7838     doc.SketchManager.InsertSketch True
7839     Set feature = NewestFeature()
7840     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7841     Set widthDimension = Nothing
7842     Remember "1", feature
7843     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7846     doc.ClearSelection2 True
7847     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7849     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7851     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7852     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7854     Set display = feature.GetFirstDisplayDimension()
7855     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7857     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7858     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7867     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7870     doc.ClearSelection2 True
7871     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7873     Set feature = doc.FirstFeature()
7874     Remember "0", feature
7875     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7878     doc.ClearSelection2 True
7879     StartSketch "XY", Nothing, 0.0#
7880     p = LocalPoint(0.0#, 0.0#, 0.0#)
7881     q = p
7882     p(0) = p(0) - 0.0125#
7883     p(1) = p(1) - 0.015#
7884     q(0) = q(0) + 0.0125#
7885     q(1) = q(1) + 0.015#
7886     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7887     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7889     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7890     EndEntity
7891     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7892     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7893     Set widthDimension = lastDimension
7894     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7896     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7898     doc.SketchManager.InsertSketch True
7899     Set feature = NewestFeature()
7900     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7901     Set widthDimension = Nothing
7902     Remember "1", feature
7903     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7906     doc.ClearSelection2 True
7907     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7909     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7911     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7912     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7914     Set display = feature.GetFirstDisplayDimension()
7915     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7917     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7918     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7925     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7928     doc.ClearSelection2 True
7929     StartSketch "XY", Nothing, 0.015#
7930     p = LocalPoint(0.0#, 0.0#, 0.015#)
7931     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7932     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7934     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7935     EndEntity
7936     Require segment, "Sketch entity creation failed"
7937     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7939     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7941     doc.SketchManager.InsertSketch True
7942     Set feature = NewestFeature()
7943     Remember "0", feature
7944     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7947     doc.ClearSelection2 True
7948     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7950     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7952     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7953     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7960     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7963     doc.ClearSelection2 True
7964     StartSketch "XY", Nothing, 0.02#
7965     p = LocalPoint(0.0#, 0.0#, 0.02#)
7966     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7967     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7969     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7970     EndEntity
7971     Require segment, "Sketch entity creation failed"
7972     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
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
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7996     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7999     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8001     doc.SketchManager.Insert3DSketch True
8002     p = Array(0.0#, 0.0#, 0.0#)
8003     q = Array(0.02#, 0.0#, 0.0#)
8004     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8005     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8007     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8008     EndEntity
8009     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8011     segment.ConstructionGeometry = False
8012     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8013     p = Array(0.02#, 0.0#, 0.0#)
8014     q = Array(0.02#, 0.02#, 0.01#)
8015     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8016     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8018     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8019     EndEntity
8020     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8022     segment.ConstructionGeometry = False
8023     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8025     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8027     doc.SketchManager.Insert3DSketch True
8028     Set feature = NewestFeature()
8029     Remember "path", feature
8030     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8033     doc.ClearSelection2 True
8034     StartSketch "YZ", Nothing, 0.0#
8035     p = LocalPoint(0.0#, 0.0#, 0.0#)
8036     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8037     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8039     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8040     EndEntity
8041     Require segment, "Sketch entity creation failed"
8042     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8044     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8046     doc.SketchManager.InsertSketch True
8047     Set feature = NewestFeature()
8048     Remember "profile", feature
8049     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8050     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8052     doc.ClearSelection2 True
8053     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8055     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8056     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8058     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8060     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8061     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8069     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8072     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8074     doc.SketchManager.Insert3DSketch True
8075     p = Array(0.0#, 0.0#, 0.0#)
8076     q = Array(0.02#, 0.0#, 0.0#)
8077     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8078     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8080     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8081     EndEntity
8082     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8084     segment.ConstructionGeometry = False
8085     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8086     p = Array(0.02#, 0.0#, 0.0#)
8087     q = Array(0.02#, 0.02#, 0.015#)
8088     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8089     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8091     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8092     EndEntity
8093     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8095     segment.ConstructionGeometry = False
8096     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8098     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8100     doc.SketchManager.Insert3DSketch True
8101     Set feature = NewestFeature()
8102     Remember "path", feature
8103     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8106     doc.ClearSelection2 True
8107     StartSketch "YZ", Nothing, 0.0#
8108     p = LocalPoint(0.0#, 0.0#, 0.0#)
8109     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8110     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8112     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8113     EndEntity
8114     Require segment, "Sketch entity creation failed"
8115     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8117     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8119     doc.SketchManager.InsertSketch True
8120     Set feature = NewestFeature()
8121     Remember "profile", feature
8122     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8125     doc.ClearSelection2 True
8126     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8128     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8129     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8131     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8133     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8134     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8143     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8146     doc.ClearSelection2 True
8147     StartSketch "XY", Nothing, 0.0#
8148     p = LocalPoint(0.0#, 0.0#, 0.0#)
8149     q = p
8150     p(0) = p(0) - 0.01#
8151     p(1) = p(1) - 0.015#
8152     q(0) = q(0) + 0.01#
8153     q(1) = q(1) + 0.015#
8154     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8155     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8157     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8158     EndEntity
8159     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8160     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8161     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8163     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8165     doc.SketchManager.InsertSketch True
8166     Set feature = NewestFeature()
8167     Remember "0", feature
8168     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8171     doc.ClearSelection2 True
8172     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8174     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8176     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8177     Remember "1", feature
8178     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8181     doc.ClearSelection2 True
8182     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8184     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8186     doc.GraphicsRedraw2
8187     Set feature = lastFeature
8188     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8197     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8200     doc.ClearSelection2 True
8201     StartSketch "XY", Nothing, 0.0#
8202     p = LocalPoint(0.0#, 0.0#, 0.0#)
8203     q = p
8204     p(0) = p(0) - 0.01#
8205     p(1) = p(1) - 0.015#
8206     q(0) = q(0) + 0.01#
8207     q(1) = q(1) + 0.015#
8208     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8209     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8211     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8212     EndEntity
8213     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8214     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8215     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8217     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8219     doc.SketchManager.InsertSketch True
8220     Set feature = NewestFeature()
8221     Remember "0", feature
8222     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8225     doc.ClearSelection2 True
8226     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8228     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8230     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8231     Remember "1", feature
8232     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8235     doc.ClearSelection2 True
8236     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8238     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8240     doc.GraphicsRedraw2
8241     Set feature = lastFeature
8242     Remember "2", feature
8243     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8246     doc.ClearSelection2 True
8247     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8249     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8251     doc.GraphicsRedraw2
8252     Set feature = lastFeature
8253     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8260     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8263     doc.ClearSelection2 True
8264     StartSketch "XY", Nothing, 0.0#
8265     p = LocalPoint(0.0#, 0.0#, 0.0#)
8266     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
8267     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8269     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8270     EndEntity
8271     Require segment, "Sketch entity creation failed"
8272     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8274     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8276     doc.SketchManager.InsertSketch True
8277     Set feature = NewestFeature()
8278     Remember "0", feature
8279     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8282     doc.ClearSelection2 True
8283     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8285     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8287     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8288     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8296     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
8300     StartSketch "XY", Nothing, 0.0#
8301     p = LocalPoint(0.0#, 0.0#, 0.0#)
8302     q = LocalPoint(0.1#, 0.06#, 0.0#)
8303     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8304     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8306     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8307     EndEntity
8308     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8309     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8310     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8314     doc.SketchManager.InsertSketch True
8315     Set feature = NewestFeature()
8316     Remember "0", feature
8317     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8320     doc.ClearSelection2 True
8321     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8322     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8330     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8333     doc.ClearSelection2 True
8334     StartSketch "XY", Nothing, 0.0#
8335     p = LocalPoint(0.0#, 0.0#, 0.0#)
8336     q = LocalPoint(0.1#, 0.06#, 0.0#)
8337     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8338     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8340     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8341     EndEntity
8342     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8343     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8344     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8348     doc.SketchManager.InsertSketch True
8349     Set feature = NewestFeature()
8350     Remember "0", feature
8351     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8354     doc.ClearSelection2 True
8355     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8356     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8365     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8368     doc.ClearSelection2 True
8369     StartSketch "XY", Nothing, 0.0#
8370     p = LocalPoint(0.0#, 0.0#, 0.0#)
8371     q = LocalPoint(0.1#, 0.06#, 0.0#)
8372     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8373     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8375     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8376     EndEntity
8377     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8378     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8379     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8381     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8383     doc.SketchManager.InsertSketch True
8384     Set feature = NewestFeature()
8385     Remember "0", feature
8386     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8389     doc.ClearSelection2 True
8390     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8391     Remember "1", feature
8392     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8395     doc.ClearSelection2 True
8396     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8397     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8398     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8407     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8410     doc.ClearSelection2 True
8411     StartSketch "XY", Nothing, 0.0#
8412     p = LocalPoint(0.0#, 0.0#, 0.0#)
8413     q = LocalPoint(0.1#, 0.06#, 0.0#)
8414     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8415     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8417     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8418     EndEntity
8419     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8420     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8421     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8423     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8425     doc.SketchManager.InsertSketch True
8426     Set feature = NewestFeature()
8427     Remember "0", feature
8428     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8431     doc.ClearSelection2 True
8432     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8433     Remember "1", feature
8434     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8437     doc.ClearSelection2 True
8438     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8439     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8440     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8449     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8452     doc.ClearSelection2 True
8453     StartSketch "XY", Nothing, 0.0#
8454     p = LocalPoint(0.0#, 0.0#, 0.0#)
8455     q = LocalPoint(0.1#, 0.06#, 0.0#)
8456     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8457     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8459     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8460     EndEntity
8461     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8462     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8463     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8465     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8467     doc.SketchManager.InsertSketch True
8468     Set feature = NewestFeature()
8469     Remember "0", feature
8470     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8473     doc.ClearSelection2 True
8474     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8475     Remember "1", feature
8476     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8479     doc.ClearSelection2 True
8480     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8481     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8482     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8491     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8494     doc.ClearSelection2 True
8495     StartSketch "XY", Nothing, 0.0#
8496     p = LocalPoint(0.0#, 0.0#, 0.0#)
8497     q = LocalPoint(0.1#, 0.06#, 0.0#)
8498     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8499     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8501     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8502     EndEntity
8503     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8504     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8505     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8507     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8509     doc.SketchManager.InsertSketch True
8510     Set feature = NewestFeature()
8511     Remember "0", feature
8512     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8515     doc.ClearSelection2 True
8516     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8517     Remember "1", feature
8518     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8521     doc.ClearSelection2 True
8522     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8523     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8524     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8533     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8536     doc.ClearSelection2 True
8537     StartSketch "XY", Nothing, 0.0#
8538     p = LocalPoint(0.0#, 0.0#, 0.0#)
8539     q = LocalPoint(0.1#, 0.06#, 0.0#)
8540     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8541     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8543     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8544     EndEntity
8545     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8546     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8547     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8549     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8551     doc.SketchManager.InsertSketch True
8552     Set feature = NewestFeature()
8553     Remember "0", feature
8554     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8557     doc.ClearSelection2 True
8558     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8559     Remember "1", feature
8560     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8563     doc.ClearSelection2 True
8564     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8565     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8566     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8576     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8579     doc.ClearSelection2 True
8580     StartSketch "XY", Nothing, 0.0#
8581     p = LocalPoint(0.0#, 0.0#, 0.0#)
8582     q = LocalPoint(0.1#, 0.06#, 0.0#)
8583     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8584     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8586     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8587     EndEntity
8588     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8589     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8590     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8592     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8594     doc.SketchManager.InsertSketch True
8595     Set feature = NewestFeature()
8596     Remember "0", feature
8597     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8600     doc.ClearSelection2 True
8601     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8602     Remember "1", feature
8603     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8606     doc.ClearSelection2 True
8607     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8608     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8609     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8610     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8620     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8623     doc.ClearSelection2 True
8624     StartSketch "XY", Nothing, 0.0#
8625     p = LocalPoint(0.0#, 0.0#, 0.0#)
8626     q = LocalPoint(0.1#, 0.06#, 0.0#)
8627     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8628     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8630     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8631     EndEntity
8632     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8633     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8634     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8636     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8638     doc.SketchManager.InsertSketch True
8639     Set feature = NewestFeature()
8640     Remember "0", feature
8641     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8644     doc.ClearSelection2 True
8645     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8646     Remember "1", feature
8647     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8650     doc.ClearSelection2 True
8651     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8652     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8653     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8654     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8663     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8666     doc.ClearSelection2 True
8667     StartSketch "XY", Nothing, 0.0#
8668     p = LocalPoint(0.0#, 0.0#, 0.0#)
8669     q = LocalPoint(0.1#, 0.06#, 0.0#)
8670     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8671     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8673     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8674     EndEntity
8675     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8676     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8677     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8679     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8681     doc.SketchManager.InsertSketch True
8682     Set feature = NewestFeature()
8683     Remember "0", feature
8684     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8687     doc.ClearSelection2 True
8688     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8689     Remember "1", feature
8690     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8693     doc.ClearSelection2 True
8694     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8695     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8696     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8709     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8712     doc.ClearSelection2 True
8713     StartSketch "XY", Nothing, 0.0#
8714     p = LocalPoint(0.0#, 0.0#, 0.0#)
8715     q = LocalPoint(0.1#, 0.06#, 0.0#)
8716     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8730     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8733     doc.ClearSelection2 True
8734     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8735     Remember "1", feature
8736     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8739     doc.ClearSelection2 True
8740     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8741     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8742     Set flangeEdges(0) = segment
8743     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8744     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8745     Set flangeEdges(1) = segment
8746     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8747     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8748     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8749     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8758     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
8762     StartSketch "XY", Nothing, 0.0#
8763     p = LocalPoint(0.0#, 0.0#, 0.0#)
8764     q = LocalPoint(0.1#, 0.06#, 0.0#)
8765     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8766     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8768     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8769     EndEntity
8770     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8771     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8772     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8774     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8776     doc.SketchManager.InsertSketch True
8777     Set feature = NewestFeature()
8778     Remember "0", feature
8779     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8782     doc.ClearSelection2 True
8783     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8784     Remember "1", feature
8785     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8788     doc.ClearSelection2 True
8789     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8790     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8791     Set flangeEdges(0) = segment
8792     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8793     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8794     Set flangeEdges(1) = segment
8795     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8796     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8797     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8798     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8807     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8810     doc.ClearSelection2 True
8811     StartSketch "XY", Nothing, 0.0#
8812     p = LocalPoint(0.0#, 0.0#, 0.0#)
8813     q = LocalPoint(0.1#, 0.06#, 0.0#)
8814     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8815     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8817     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8818     EndEntity
8819     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8820     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8821     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8823     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8825     doc.SketchManager.InsertSketch True
8826     Set feature = NewestFeature()
8827     Remember "0", feature
8828     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8831     doc.ClearSelection2 True
8832     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8833     Remember "1", feature
8834     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8837     doc.ClearSelection2 True
8838     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8839     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8840     Set flangeEdges(0) = segment
8841     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8842     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8843     Set flangeEdges(1) = segment
8844     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8845     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8846     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8847     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8856     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8859     doc.ClearSelection2 True
8860     StartSketch "XY", Nothing, 0.0#
8861     p = LocalPoint(0.0#, 0.0#, 0.0#)
8862     q = LocalPoint(0.1#, 0.06#, 0.0#)
8863     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8864     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8866     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8867     EndEntity
8868     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8869     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8870     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8872     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8874     doc.SketchManager.InsertSketch True
8875     Set feature = NewestFeature()
8876     Remember "0", feature
8877     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8880     doc.ClearSelection2 True
8881     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8882     Remember "1", feature
8883     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8886     doc.ClearSelection2 True
8887     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8888     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8889     Set flangeEdges(0) = segment
8890     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8891     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8892     Set flangeEdges(1) = segment
8893     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8894     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8895     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8896     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8905     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8908     doc.ClearSelection2 True
8909     StartSketch "XY", Nothing, 0.0#
8910     p = LocalPoint(0.0#, 0.0#, 0.0#)
8911     q = LocalPoint(0.1#, 0.06#, 0.0#)
8912     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8913     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8915     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8916     EndEntity
8917     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8918     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8919     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8921     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8923     doc.SketchManager.InsertSketch True
8924     Set feature = NewestFeature()
8925     Remember "0", feature
8926     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8929     doc.ClearSelection2 True
8930     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8931     Remember "1", feature
8932     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8935     doc.ClearSelection2 True
8936     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8937     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8938     Set flangeEdges(0) = segment
8939     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8940     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8941     Set flangeEdges(1) = segment
8942     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8943     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8944     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8945     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8954     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8957     doc.ClearSelection2 True
8958     StartSketch "XY", Nothing, 0.0#
8959     p = LocalPoint(0.0#, 0.0#, 0.0#)
8960     q = LocalPoint(0.1#, 0.06#, 0.0#)
8961     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8962     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8964     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8965     EndEntity
8966     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8967     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8968     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8970     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8972     doc.SketchManager.InsertSketch True
8973     Set feature = NewestFeature()
8974     Remember "0", feature
8975     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8978     doc.ClearSelection2 True
8979     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8980     Remember "1", feature
8981     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8984     doc.ClearSelection2 True
8985     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8986     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8987     Set flangeEdges(0) = segment
8988     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8989     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8990     Set flangeEdges(1) = segment
8991     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8992     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8993     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8994     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9003     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9006     doc.ClearSelection2 True
9007     StartSketch "XY", Nothing, 0.0#
9008     p = LocalPoint(0.0#, 0.0#, 0.0#)
9009     q = LocalPoint(0.1#, 0.06#, 0.0#)
9010     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9011     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9013     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9014     EndEntity
9015     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9016     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9017     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9021     doc.SketchManager.InsertSketch True
9022     Set feature = NewestFeature()
9023     Remember "0", feature
9024     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9027     doc.ClearSelection2 True
9028     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9029     Remember "1", feature
9030     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9033     doc.ClearSelection2 True
9034     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9035     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9036     Remember "2", feature
9037     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9040     doc.ClearSelection2 True
9041     p = Array(0.05#, 0.06#, 0.022#)
9042     p(2) = FlangeTop(p(2), 2, 1)
9043     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9044     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9053     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9056     doc.ClearSelection2 True
9057     StartSketch "XY", Nothing, 0.0#
9058     p = LocalPoint(0.0#, 0.0#, 0.0#)
9059     q = LocalPoint(0.1#, 0.06#, 0.0#)
9060     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9061     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9063     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9064     EndEntity
9065     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9066     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9067     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9069     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9071     doc.SketchManager.InsertSketch True
9072     Set feature = NewestFeature()
9073     Remember "0", feature
9074     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9077     doc.ClearSelection2 True
9078     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9079     Remember "1", feature
9080     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9083     doc.ClearSelection2 True
9084     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9085     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9086     Remember "2", feature
9087     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9090     doc.ClearSelection2 True
9091     p = Array(0.05#, 0.06#, 0.022#)
9092     p(2) = FlangeTop(p(2), 2, 1)
9093     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9094     Remember "3", feature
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
9115     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9118     doc.ClearSelection2 True
9119     StartSketch "XY", Nothing, 0.0#
9120     p = LocalPoint(0.0#, 0.0#, 0.0#)
9121     q = LocalPoint(0.1#, 0.06#, 0.0#)
9122     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9142     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9145     doc.ClearSelection2 True
9146     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9147     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9148     Remember "2", feature
9149     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9152     doc.ClearSelection2 True
9153     p = Array(0.05#, 0.06#, 0.022#)
9154     p(2) = FlangeTop(p(2), 2, 1)
9155     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9156     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9165     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9168     doc.ClearSelection2 True
9169     StartSketch "XY", Nothing, 0.0#
9170     p = LocalPoint(0.0#, 0.0#, 0.0#)
9171     q = LocalPoint(0.1#, 0.06#, 0.0#)
9172     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9173     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9175     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9176     EndEntity
9177     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9178     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9179     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9181     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9183     doc.SketchManager.InsertSketch True
9184     Set feature = NewestFeature()
9185     Remember "0", feature
9186     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9189     doc.ClearSelection2 True
9190     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9191     Remember "1", feature
9192     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9195     doc.ClearSelection2 True
9196     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9197     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9198     Remember "2", feature
9199     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9202     doc.ClearSelection2 True
9203     p = Array(0.05#, 0.06#, 0.022#)
9204     p(2) = FlangeTop(p(2), 2, 1)
9205     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9206     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9215     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9218     doc.ClearSelection2 True
9219     StartSketch "XY", Nothing, 0.0#
9220     p = LocalPoint(0.0#, 0.0#, 0.0#)
9221     q = LocalPoint(0.1#, 0.06#, 0.0#)
9222     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9223     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9225     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9226     EndEntity
9227     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9228     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9229     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9233     doc.SketchManager.InsertSketch True
9234     Set feature = NewestFeature()
9235     Remember "0", feature
9236     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9239     doc.ClearSelection2 True
9240     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9241     Remember "1", feature
9242     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9245     doc.ClearSelection2 True
9246     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9247     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9248     Set flangeEdges(0) = segment
9249     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9250     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9251     Set flangeEdges(1) = segment
9252     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9253     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
9254     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9255     Remember "2", feature
9256     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9259     doc.ClearSelection2 True
9260     Set feature = FoldedFlatPattern()
9261     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9270     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9273     doc.ClearSelection2 True
9274     StartSketch "XY", Nothing, 0.0#
9275     p = LocalPoint(0.0#, 0.0#, 0.0#)
9276     q = LocalPoint(0.1#, 0.06#, 0.0#)
9277     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9278     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9280     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9281     EndEntity
9282     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9283     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9284     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9286     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9288     doc.SketchManager.InsertSketch True
9289     Set feature = NewestFeature()
9290     Remember "0", feature
9291     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9294     doc.ClearSelection2 True
9295     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9296     Remember "1", feature
9297     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9300     doc.ClearSelection2 True
9301     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9302     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
9303     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9312     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9315     doc.ClearSelection2 True
9316     StartSketch "XY", Nothing, 0.0#
9317     p = LocalPoint(0.0#, 0.0#, 0.0#)
9318     q = LocalPoint(0.1#, 0.06#, 0.0#)
9319     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9320     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9322     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9323     EndEntity
9324     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9325     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9326     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9328     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9330     doc.SketchManager.InsertSketch True
9331     Set feature = NewestFeature()
9332     Remember "0", feature
9333     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9336     doc.ClearSelection2 True
9337     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9338     Remember "1", feature
9339     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
9343     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9344     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9345     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9354     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9357     doc.ClearSelection2 True
9358     StartSketch "XY", Nothing, 0.0#
9359     p = LocalPoint(0.0#, 0.0#, 0.0#)
9360     q = LocalPoint(0.1#, 0.06#, 0.0#)
9361     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9381     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9384     doc.ClearSelection2 True
9385     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9386     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9387     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9396     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9399     doc.ClearSelection2 True
9400     StartSketch "XY", Nothing, 0.0#
9401     p = LocalPoint(0.0#, 0.0#, 0.0#)
9402     q = LocalPoint(0.1#, 0.06#, 0.0#)
9403     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9404     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9406     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9407     EndEntity
9408     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9409     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9410     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9412     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9414     doc.SketchManager.InsertSketch True
9415     Set feature = NewestFeature()
9416     Remember "0", feature
9417     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9420     doc.ClearSelection2 True
9421     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9422     Remember "1", feature
9423     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9426     doc.ClearSelection2 True
9427     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9428     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9429     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9437     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9440     doc.ClearSelection2 True
9441     StartSketch "XY", Nothing, 0.0#
9442     p = LocalPoint(0.0#, 0.0#, 0.0#)
9443     q = LocalPoint(0.1#, 0.06#, 0.0#)
9444     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9457     Remember "0", feature
9458     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9461     doc.ClearSelection2 True
9462     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9463     Remember "1", feature
9464     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9467     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9469     doc.ClearSelection2 True
9470     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9471     Set feature = BreakCornerFeature(0.003#)
9472     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9480     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9483     doc.ClearSelection2 True
9484     StartSketch "XY", Nothing, 0.0#
9485     p = LocalPoint(0.0#, 0.0#, 0.0#)
9486     q = LocalPoint(0.1#, 0.06#, 0.0#)
9487     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9488     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9490     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9491     EndEntity
9492     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9493     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9494     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9496     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9498     doc.SketchManager.InsertSketch True
9499     Set feature = NewestFeature()
9500     Remember "0", feature
9501     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9504     doc.ClearSelection2 True
9505     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9506     Remember "1", feature
9507     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9510     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9512     doc.ClearSelection2 True
9513     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9514     Set feature = BreakCornerFeature(0.005#)
9515     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9523     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9526     doc.ClearSelection2 True
9527     StartSketch "XY", Nothing, 0.0#
9528     p = LocalPoint(0.0#, 0.0#, 0.0#)
9529     q = LocalPoint(0.1#, 0.06#, 0.0#)
9530     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9531     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9533     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9534     EndEntity
9535     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9536     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9537     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9539     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9541     doc.SketchManager.InsertSketch True
9542     Set feature = NewestFeature()
9543     Remember "0", feature
9544     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9545     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9547     doc.ClearSelection2 True
9548     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9549     Remember "1", feature
9550     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9553     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9555     doc.ClearSelection2 True
9556     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9557     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9558     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9559     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9560     Set feature = BreakCornerFeature(0.003#)
9561     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9570     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9573     doc.ClearSelection2 True
9574     StartSketch "XY", Nothing, 0.0#
9575     p = LocalPoint(0.0#, 0.0#, 0.0#)
9576     q = LocalPoint(0.1#, 0.06#, 0.0#)
9577     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9597     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9600     doc.ClearSelection2 True
9601     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9602     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9604     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9605     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9616     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9619     doc.ClearSelection2 True
9620     StartSketch "XY", Nothing, 0.0#
9621     p = LocalPoint(0.0#, 0.0#, 0.0#)
9622     q = LocalPoint(0.1#, 0.06#, 0.0#)
9623     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9624     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9626     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9627     EndEntity
9628     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9629     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9630     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9632     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9634     doc.SketchManager.InsertSketch True
9635     Set feature = NewestFeature()
9636     Remember "0", feature
9637     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9640     doc.ClearSelection2 True
9641     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9642     Remember "1", feature
9643     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9646     doc.ClearSelection2 True
9647     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9648     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9650     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9651     Remember "hole", feature
9652     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9655     doc.ClearSelection2 True
9656     Set axis1 = WorldAxis(1, 0, 0)
9657     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9661     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9663     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9664     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9666     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9668     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9669     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9680     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9683     doc.ClearSelection2 True
9684     StartSketch "XY", Nothing, 0.0#
9685     p = LocalPoint(0.0#, 0.0#, 0.0#)
9686     q = LocalPoint(0.1#, 0.06#, 0.0#)
9687     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9688     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9690     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9691     EndEntity
9692     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9693     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9694     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9696     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9698     doc.SketchManager.InsertSketch True
9699     Set feature = NewestFeature()
9700     Remember "0", feature
9701     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9704     doc.ClearSelection2 True
9705     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9706     Remember "1", feature
9707     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9710     doc.ClearSelection2 True
9711     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9712     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9714     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9715     Remember "hole", feature
9716     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9719     doc.ClearSelection2 True
9720     Set axis1 = WorldAxis(1, 0, 0)
9721     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9725     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9727     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9728     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9730     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9732     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9733     Remember "pattern", feature
9734     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9737     doc.ClearSelection2 True
9738     Set feature = ReferencePlane("YZ", 0.05#)
9739     Remember "4", feature
9740     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9743     doc.ClearSelection2 True
9744     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9748     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9749     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9751     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9752     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9754     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9756     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9757     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9768     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9769     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9771     doc.ClearSelection2 True
9772     StartSketch "XY", Nothing, 0.0#
9773     p = LocalPoint(0.0#, 0.0#, 0.0#)
9774     q = LocalPoint(0.1#, 0.06#, 0.0#)
9775     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9776     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9778     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9779     EndEntity
9780     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9781     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9782     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9784     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9786     doc.SketchManager.InsertSketch True
9787     Set feature = NewestFeature()
9788     Remember "0", feature
9789     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9792     doc.ClearSelection2 True
9793     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9794     Remember "1", feature
9795     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9798     doc.ClearSelection2 True
9799     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9800     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9802     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9803     Remember "hole", feature
9804     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     Set axis1 = WorldAxis(1, 0, 0)
9809     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9811     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9813     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9815     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9816     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9818     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9820     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9821     Remember "pattern", feature
9822     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9825     doc.ClearSelection2 True
9826     Set feature = ReferencePlane("YZ", 0.05#)
9827     Remember "4", feature
9828     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9831     doc.ClearSelection2 True
9832     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9834     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9836     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9837     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9839     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9840     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9842     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9844     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9845     Remember "5", feature
9846     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9849     doc.ClearSelection2 True
9850     Set feature = FoldedFlatPattern()
9851     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9857     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9860     doc.ClearSelection2 True
9861     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9862     Set feature = InsertComponent("P01a", "block", transform, True)
9863     Remember "0", feature
9864     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9867     doc.ClearSelection2 True
9868     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9869     Set feature = InsertComponent("P02a", "ring", transform, False)
9870     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9876     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9879     doc.ClearSelection2 True
9880     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9881     Set feature = InsertComponent("P01a", "block", transform, True)
9882     Remember "0", feature
9883     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9886     doc.ClearSelection2 True
9887     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9888     Set feature = InsertComponent("P02a", "ring", transform, False)
9889     Remember "1", feature
9890     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9893     doc.ClearSelection2 True
9894     Set feature = components("block")
9895     Ground feature, False
9896     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9902     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9905     doc.ClearSelection2 True
9906     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9907     Set feature = InsertComponent("P01a", "block", transform, True)
9908     Remember "0", feature
9909     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9912     doc.ClearSelection2 True
9913     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9914     Set feature = InsertComponent("P02a", "ring", transform, False)
9915     Remember "1", feature
9916     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9919     doc.ClearSelection2 True
9920     Set feature = components("ring")
9921     Ground feature, True
9922     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9928     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9931     doc.ClearSelection2 True
9932     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9933     Set feature = InsertComponent("P01a", "block", transform, True)
9934     Remember "0", feature
9935     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9938     doc.ClearSelection2 True
9939     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9940     Set feature = InsertComponent("P02a", "ring", transform, False)
9941     Remember "1", feature
9942     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9945     doc.ClearSelection2 True
9946     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9948     feature.Visible = 0
9949     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9955     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9958     doc.ClearSelection2 True
9959     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9960     Set feature = InsertComponent("P01a", "block", transform, True)
9961     Remember "0", feature
9962     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9965     doc.ClearSelection2 True
9966     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9967     Set feature = InsertComponent("P02a", "ring", transform, False)
9968     Remember "1", feature
9969     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9972     doc.ClearSelection2 True
9973     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9975     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9976     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9982     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9985     doc.ClearSelection2 True
9986     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9987     Set feature = InsertComponent("P01a", "block", transform, True)
9988     Remember "0", feature
9989     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9992     doc.ClearSelection2 True
9993     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9994     Set feature = InsertComponent("P02a", "ring", transform, False)
9995     Remember "1", feature
9996     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9999     doc.ClearSelection2 True
10000     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10002     doc.ClearSelection2 True
10003     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10004     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10005     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10006     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
10012     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10017     Set feature = InsertComponent("P01a", "block", transform, True)
10018     Remember "0", feature
10019     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10022     doc.ClearSelection2 True
10023     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10024     Set feature = InsertComponent("P02a", "ring", transform, False)
10025     Remember "1", feature
10026     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10029     doc.ClearSelection2 True
10030     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10032     doc.ClearSelection2 True
10033     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10034     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10035     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10036     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
10042     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10045     doc.ClearSelection2 True
10046     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10047     Set feature = InsertComponent("P01a", "block", transform, True)
10048     Remember "0", feature
10049     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10050     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10052     doc.ClearSelection2 True
10053     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10054     Set feature = InsertComponent("P02a", "ring", transform, False)
10055     Remember "1", feature
10056     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10059     doc.ClearSelection2 True
10060     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10062     doc.ClearSelection2 True
10063     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10064     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10065     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10066     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10072     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10075     doc.ClearSelection2 True
10076     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10077     Set feature = InsertComponent("P01a", "block", transform, True)
10078     Remember "0", feature
10079     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10082     doc.ClearSelection2 True
10083     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10084     Set feature = InsertComponent("P02a", "ring", transform, False)
10085     Remember "1", feature
10086     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10089     doc.ClearSelection2 True
10090     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10092     doc.ClearSelection2 True
10093     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10094     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10095     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10096     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10102     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10105     doc.ClearSelection2 True
10106     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10107     Set feature = InsertComponent("P01a", "block", transform, True)
10108     Remember "0", feature
10109     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10112     doc.ClearSelection2 True
10113     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10114     Set feature = InsertComponent("P02a", "ring", transform, False)
10115     Remember "1", feature
10116     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10119     doc.ClearSelection2 True
10120     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10122     doc.ClearSelection2 True
10123     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10124     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10125     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10126     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10132     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10135     doc.ClearSelection2 True
10136     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10137     Set feature = InsertComponent("P01a", "block", transform, True)
10138     Remember "0", feature
10139     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10142     doc.ClearSelection2 True
10143     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10144     Set feature = InsertComponent("P02a", "ring", transform, False)
10145     Remember "1", feature
10146     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10149     doc.ClearSelection2 True
10150     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10152     doc.ClearSelection2 True
10153     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10154     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10155     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10156     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10162     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10165     doc.ClearSelection2 True
10166     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10167     Set feature = InsertComponent("P03a", "P03a", transform, True)
10168     Remember "0", feature
10169     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10172     doc.ClearSelection2 True
10173     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10174     Set feature = InsertComponent("P16a", "P16a", transform, False)
10175     Remember "1", feature
10176     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10179     doc.ClearSelection2 True
10180     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10182     doc.ClearSelection2 True
10183     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10184     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10185     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10186     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10188     doc.ClearSelection2 True
10189     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10190     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10191     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10192     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10198     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10201     doc.ClearSelection2 True
10202     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10203     Set feature = InsertComponent("P03a", "P03a", transform, True)
10204     Remember "0", feature
10205     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10208     doc.ClearSelection2 True
10209     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10210     Set feature = InsertComponent("P16a", "P16a", transform, False)
10211     Remember "1", feature
10212     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10215     doc.ClearSelection2 True
10216     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10218     doc.ClearSelection2 True
10219     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10220     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10221     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10222     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10224     doc.ClearSelection2 True
10225     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10226     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10227     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10228     Remember "2", feature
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
10240     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10243     doc.ClearSelection2 True
10244     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10245     Set feature = InsertComponent("P01a", "P01a", transform, True)
10246     Remember "0", feature
10247     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10250     doc.ClearSelection2 True
10251     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10252     Set feature = InsertComponent("P16a", "P16a", transform, False)
10253     Remember "1", feature
10254     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10257     doc.ClearSelection2 True
10258     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10259     tangentTry = 0
10260     tangentAlign = 1
10261     tangentLog = ""
10262     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10264         doc.ClearSelection2 True
10265         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10266         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10267         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10268         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10269         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10270         If tangentOk Then Exit Do
10271         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10272         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10274         doc.EditUndo2 1
10275         tangentAlign = 1 - tangentAlign
10276         tangentTry = tangentTry + 1
    Loop
10278     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10279     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10280     Remember "2", feature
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
10292     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10295     doc.ClearSelection2 True
10296     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10297     Set feature = InsertComponent("P01a", "P01a", transform, True)
10298     Remember "0", feature
10299     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10302     doc.ClearSelection2 True
10303     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10304     Set feature = InsertComponent("P16a", "P16a", transform, False)
10305     Remember "1", feature
10306     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10309     doc.ClearSelection2 True
10310     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10311     tangentTry = 0
10312     tangentAlign = 0
10313     tangentLog = ""
10314     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10316         doc.ClearSelection2 True
10317         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10318         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10319         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10320         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10321         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10322         If tangentOk Then Exit Do
10323         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10324         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10326         doc.EditUndo2 1
10327         tangentAlign = 1 - tangentAlign
10328         tangentTry = tangentTry + 1
    Loop
10330     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10331     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10332     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10341     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10344     doc.ClearSelection2 True
10345     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10346     Set feature = InsertComponent("P01a", "block", transform, True)
10347     Remember "0", feature
10348     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10351     doc.ClearSelection2 True
10352     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10353     Set feature = InsertComponent("P02a", "ring", transform, False)
10354     Remember "1", feature
10355     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10358     doc.ClearSelection2 True
10359     Set axis1 = WorldAxis(1, 0, 0)
10360     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10362     doc.ClearSelection2 True
10363     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10365     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10367     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10369     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10371     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10373     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10375     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10376     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10385     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10388     doc.ClearSelection2 True
10389     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10390     Set feature = InsertComponent("P01a", "block", transform, True)
10391     Remember "0", feature
10392     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10395     doc.ClearSelection2 True
10396     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10397     Set feature = InsertComponent("P02a", "ring", transform, False)
10398     Remember "1", feature
10399     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10402     doc.ClearSelection2 True
10403     Set axis1 = WorldAxis(1, 0, 0)
10404     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10406     doc.ClearSelection2 True
10407     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10409     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10411     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10413     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10415     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10417     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10419     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10420     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10426     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10429     doc.ClearSelection2 True
10430     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10431     Set feature = InsertComponent("P01a", "block", transform, True)
10432     Remember "0", feature
10433     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10436     doc.ClearSelection2 True
10437     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10438     Set feature = InsertComponent("P02a", "ring", transform, False)
10439     Remember "1", feature
10440     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10443     doc.ClearSelection2 True
10444     AddConfigurationState "second", Array("ring"), "master"
10445     Set feature = lastFeature
10446     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10452     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10455     doc.ClearSelection2 True
10456     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10457     Set feature = InsertComponent("P01a", "block", transform, True)
10458     Remember "0", feature
10459     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10462     doc.ClearSelection2 True
10463     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10464     Set feature = InsertComponent("P02a", "ring", transform, False)
10465     Remember "1", feature
10466     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10469     doc.ClearSelection2 True
10470     AddConfigurationState "second", Array("ring"), "second"
10471     Set feature = lastFeature
10472     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10478     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10481     doc.ClearSelection2 True
10482     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10483     Set feature = InsertComponent("P01a", "block", transform, True)
10484     Remember "0", feature
10485     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10488     doc.ClearSelection2 True
10489     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10490     Set feature = InsertComponent("P02a", "ring", transform, False)
10491     Remember "1", feature
10492     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10495     doc.ClearSelection2 True
10496     AddDisplayStateState "View1", Array("ring"), "Default"
10497     Set feature = lastFeature
10498     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10504     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10507     doc.ClearSelection2 True
10508     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10509     Set feature = InsertComponent("P01a", "block", transform, True)
10510     Remember "0", feature
10511     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10514     doc.ClearSelection2 True
10515     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10516     Set feature = InsertComponent("P02a", "ring", transform, False)
10517     Remember "1", feature
10518     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10521     doc.ClearSelection2 True
10522     AddDisplayStateState "View1", Array("ring"), "View1"
10523     Set feature = lastFeature
10524     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10531     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10534     doc.ClearSelection2 True
10535     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10536     Set feature = InsertComponent("P01a", "block", transform, True)
10537     Remember "0", feature
10538     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10541     doc.ClearSelection2 True
10542     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10543     Set feature = InsertComponent("P02a", "ring", transform, False)
10544     Remember "1", feature
10545     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10548     doc.ClearSelection2 True
10549     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10551     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10553     doc.GraphicsRedraw2
10554     Set feature = lastFeature
10555     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10562     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10565     doc.ClearSelection2 True
10566     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10567     Set feature = InsertComponent("P01a", "block", transform, True)
10568     Remember "0", feature
10569     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10572     doc.ClearSelection2 True
10573     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10574     Set feature = InsertComponent("P02a", "ring", transform, False)
10575     Remember "1", feature
10576     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10579     doc.ClearSelection2 True
10580     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10582     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10584     doc.GraphicsRedraw2
10585     Set feature = lastFeature
10586     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10593     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10596     doc.ClearSelection2 True
10597     StartSketch "XZ", Nothing, 0.0#
10598     p = LocalPoint(0.0#, 0.0#, 0.0#)
10599     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10600     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10602     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10603     EndEntity
10604     Require segment, "Sketch entity creation failed"
10605     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10609     doc.SketchManager.InsertSketch True
10610     Set feature = NewestFeature()
10611     Remember "axis_circle", feature
10612     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10615     doc.ClearSelection2 True
10616     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10617     Remember "curve", feature
10618     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10621     doc.ClearSelection2 True
10622     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10623     Remember "profile_plane", feature
10624     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10627     doc.ClearSelection2 True
10628     StartSketchOnFeature Ref("profile_plane")
10629     VerifyProfilePlane
10630     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10631     ProfileCentre p
10632     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10633     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10635     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10636     EndEntity
10637     Require segment, "Sketch entity creation failed"
10638     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10639     PierceCircle segment, Ref("curve")
10640     profileCircleRadius = 0.001#
10641     DiagCircleCentre segment
10642     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10644     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10646     doc.SketchManager.InsertSketch True
10647     Set feature = NewestFeature()
10648     Remember "profile", feature
10649     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10652     doc.ClearSelection2 True
10653     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10654     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10661     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10664     doc.ClearSelection2 True
10665     StartSketch "XZ", Nothing, 0.0#
10666     p = LocalPoint(0.0#, 0.0#, 0.0#)
10667     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10668     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10670     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10671     EndEntity
10672     Require segment, "Sketch entity creation failed"
10673     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10677     doc.SketchManager.InsertSketch True
10678     Set feature = NewestFeature()
10679     Remember "axis_circle", feature
10680     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10683     doc.ClearSelection2 True
10684     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10685     Remember "curve", feature
10686     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10689     doc.ClearSelection2 True
10690     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10691     Remember "profile_plane", feature
10692     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10695     doc.ClearSelection2 True
10696     StartSketchOnFeature Ref("profile_plane")
10697     VerifyProfilePlane
10698     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10699     ProfileCentre p
10700     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10701     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10703     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10704     EndEntity
10705     Require segment, "Sketch entity creation failed"
10706     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10707     PierceCircle segment, Ref("curve")
10708     profileCircleRadius = 0.001#
10709     DiagCircleCentre segment
10710     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10712     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10714     doc.SketchManager.InsertSketch True
10715     Set feature = NewestFeature()
10716     Remember "profile", feature
10717     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10720     doc.ClearSelection2 True
10721     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10722     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10729     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10732     doc.ClearSelection2 True
10733     StartSketch "XZ", Nothing, 0.0#
10734     p = LocalPoint(0.0#, 0.0#, 0.0#)
10735     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10736     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10738     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10739     EndEntity
10740     Require segment, "Sketch entity creation failed"
10741     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10743     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10745     doc.SketchManager.InsertSketch True
10746     Set feature = NewestFeature()
10747     Remember "axis_circle", feature
10748     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10751     doc.ClearSelection2 True
10752     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10753     Remember "curve", feature
10754     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10757     doc.ClearSelection2 True
10758     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10759     Remember "profile_plane", feature
10760     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10763     doc.ClearSelection2 True
10764     StartSketchOnFeature Ref("profile_plane")
10765     VerifyProfilePlane
10766     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10767     ProfileCentre p
10768     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10769     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10771     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10772     EndEntity
10773     Require segment, "Sketch entity creation failed"
10774     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10775     PierceCircle segment, Ref("curve")
10776     profileCircleRadius = 0.001#
10777     DiagCircleCentre segment
10778     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10780     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10782     doc.SketchManager.InsertSketch True
10783     Set feature = NewestFeature()
10784     Remember "profile", feature
10785     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10788     doc.ClearSelection2 True
10789     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10790     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10797     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10800     doc.ClearSelection2 True
10801     StartSketch "XZ", Nothing, 0.0#
10802     p = LocalPoint(0.0#, 0.0#, 0.0#)
10803     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10804     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10806     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10807     EndEntity
10808     Require segment, "Sketch entity creation failed"
10809     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10811     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10813     doc.SketchManager.InsertSketch True
10814     Set feature = NewestFeature()
10815     Remember "axis_circle", feature
10816     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10819     doc.ClearSelection2 True
10820     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10821     Remember "curve", feature
10822     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10825     doc.ClearSelection2 True
10826     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10827     Remember "profile_plane", feature
10828     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10831     doc.ClearSelection2 True
10832     StartSketchOnFeature Ref("profile_plane")
10833     VerifyProfilePlane
10834     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10835     ProfileCentre p
10836     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10837     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10839     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10840     EndEntity
10841     Require segment, "Sketch entity creation failed"
10842     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10843     PierceCircle segment, Ref("curve")
10844     profileCircleRadius = 0.001#
10845     DiagCircleCentre segment
10846     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10848     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10850     doc.SketchManager.InsertSketch True
10851     Set feature = NewestFeature()
10852     Remember "profile", feature
10853     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10856     doc.ClearSelection2 True
10857     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10858     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10865     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10868     doc.ClearSelection2 True
10869     StartSketch "XZ", Nothing, 0.0#
10870     p = LocalPoint(0.0#, 0.0#, 0.0#)
10871     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10872     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10874     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10875     EndEntity
10876     Require segment, "Sketch entity creation failed"
10877     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10881     doc.SketchManager.InsertSketch True
10882     Set feature = NewestFeature()
10883     Remember "axis_circle", feature
10884     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10887     doc.ClearSelection2 True
10888     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10889     Remember "curve", feature
10890     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10893     doc.ClearSelection2 True
10894     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10895     Remember "profile_plane", feature
10896     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10899     doc.ClearSelection2 True
10900     StartSketchOnFeature Ref("profile_plane")
10901     VerifyProfilePlane
10902     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10903     ProfileCentre p
10904     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10905     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10907     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10908     EndEntity
10909     Require segment, "Sketch entity creation failed"
10910     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10911     PierceCircle segment, Ref("curve")
10912     profileCircleRadius = 0.001#
10913     DiagCircleCentre segment
10914     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10916     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10918     doc.SketchManager.InsertSketch True
10919     Set feature = NewestFeature()
10920     Remember "profile", feature
10921     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10924     doc.ClearSelection2 True
10925     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10926     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10933     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10936     doc.ClearSelection2 True
10937     StartSketch "XZ", Nothing, 0.0#
10938     p = LocalPoint(0.0#, 0.0#, 0.0#)
10939     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10940     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10942     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10943     EndEntity
10944     Require segment, "Sketch entity creation failed"
10945     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10947     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10949     doc.SketchManager.InsertSketch True
10950     Set feature = NewestFeature()
10951     Remember "axis_circle", feature
10952     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10955     doc.ClearSelection2 True
10956     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10957     Remember "curve", feature
10958     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10961     doc.ClearSelection2 True
10962     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10963     Remember "profile_plane", feature
10964     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10967     doc.ClearSelection2 True
10968     StartSketchOnFeature Ref("profile_plane")
10969     VerifyProfilePlane
10970     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10971     ProfileCentre p
10972     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10973     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10975     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10976     EndEntity
10977     Require segment, "Sketch entity creation failed"
10978     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10979     PierceCircle segment, Ref("curve")
10980     profileCircleRadius = 0.001#
10981     DiagCircleCentre segment
10982     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10984     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10986     doc.SketchManager.InsertSketch True
10987     Set feature = NewestFeature()
10988     Remember "profile", feature
10989     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10992     doc.ClearSelection2 True
10993     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10994     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11001     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11004     doc.ClearSelection2 True
11005     StartSketch "XZ", Nothing, 0.0#
11006     p = LocalPoint(0.0#, 0.0#, 0.0#)
11007     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11008     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11010     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11011     EndEntity
11012     Require segment, "Sketch entity creation failed"
11013     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11015     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11017     doc.SketchManager.InsertSketch True
11018     Set feature = NewestFeature()
11019     Remember "axis_circle", feature
11020     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
11021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11023     doc.ClearSelection2 True
11024     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
11025     Remember "curve", feature
11026     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11029     doc.ClearSelection2 True
11030     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11031     Remember "profile_plane", feature
11032     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11035     doc.ClearSelection2 True
11036     StartSketchOnFeature Ref("profile_plane")
11037     VerifyProfilePlane
11038     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11039     ProfileCentre p
11040     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11041     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11043     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11044     EndEntity
11045     Require segment, "Sketch entity creation failed"
11046     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11047     PierceCircle segment, Ref("curve")
11048     profileCircleRadius = 0.001#
11049     DiagCircleCentre segment
11050     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11054     doc.SketchManager.InsertSketch True
11055     Set feature = NewestFeature()
11056     Remember "profile", feature
11057     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11060     doc.ClearSelection2 True
11061     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11062     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11069     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11072     doc.ClearSelection2 True
11073     StartSketch "XZ", Nothing, 0.0#
11074     p = LocalPoint(0.0#, 0.0#, 0.0#)
11075     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11076     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11078     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11079     EndEntity
11080     Require segment, "Sketch entity creation failed"
11081     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11085     doc.SketchManager.InsertSketch True
11086     Set feature = NewestFeature()
11087     Remember "axis_circle", feature
11088     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11091     doc.ClearSelection2 True
11092     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
11093     Remember "curve", feature
11094     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11097     doc.ClearSelection2 True
11098     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11099     Remember "profile_plane", feature
11100     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11103     doc.ClearSelection2 True
11104     StartSketchOnFeature Ref("profile_plane")
11105     VerifyProfilePlane
11106     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11107     ProfileCentre p
11108     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11109     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11111     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11112     EndEntity
11113     Require segment, "Sketch entity creation failed"
11114     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11115     PierceCircle segment, Ref("curve")
11116     profileCircleRadius = 0.001#
11117     DiagCircleCentre segment
11118     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11120     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11122     doc.SketchManager.InsertSketch True
11123     Set feature = NewestFeature()
11124     Remember "profile", feature
11125     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11128     doc.ClearSelection2 True
11129     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11130     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11139     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11142     doc.ClearSelection2 True
11143     StartSketch "XZ", Nothing, 0.0#
11144     p = LocalPoint(0.0#, 0.0#, 0.0#)
11145     q = LocalPoint(0.04#, 0.0#, 0.0#)
11146     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11147     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11149     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11150     EndEntity
11151     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11153     segment.ConstructionGeometry = False
11154     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11155     p = LocalPoint(0.04#, 0.0#, 0.0#)
11156     q = LocalPoint(0.04#, 0.0#, 0.005#)
11157     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11158     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11160     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11161     EndEntity
11162     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11164     segment.ConstructionGeometry = False
11165     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11166     p = LocalPoint(0.04#, 0.0#, 0.005#)
11167     q = LocalPoint(0.005#, 0.0#, 0.005#)
11168     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11169     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11171     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11172     EndEntity
11173     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11175     segment.ConstructionGeometry = False
11176     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11177     p = LocalPoint(0.005#, 0.0#, 0.005#)
11178     q = LocalPoint(0.005#, 0.0#, 0.03#)
11179     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11180     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11182     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11183     EndEntity
11184     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11186     segment.ConstructionGeometry = False
11187     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11188     p = LocalPoint(0.005#, 0.0#, 0.03#)
11189     q = LocalPoint(0.0#, 0.0#, 0.03#)
11190     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11191     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11193     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11194     EndEntity
11195     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11197     segment.ConstructionGeometry = False
11198     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11199     p = LocalPoint(0.0#, 0.0#, 0.03#)
11200     q = LocalPoint(0.0#, 0.0#, 0.0#)
11201     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11202     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11204     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11205     EndEntity
11206     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11208     segment.ConstructionGeometry = False
11209     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11211     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11213     doc.SketchManager.InsertSketch True
11214     Set feature = NewestFeature()
11215     Remember "0", feature
11216     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11219     doc.ClearSelection2 True
11220     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11222     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11224     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11225     Remember "1", feature
11226     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11229     doc.ClearSelection2 True
11230     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11231     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11233     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11234     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
11239     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11242     doc.ClearSelection2 True
11243     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11244     Set feature = doc
11245     Remember "0", feature
End Sub
