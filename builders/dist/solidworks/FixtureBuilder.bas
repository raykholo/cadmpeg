Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.23.2 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.23.2"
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
163     On Error GoTo Fatal
164     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
166     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
168     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
170     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
171         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
172             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
174             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
178     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
179     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
181     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
183     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
184     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
186     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
188     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
189     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
191     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
193     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
194     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
196     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
198     revision = app.RevisionNumber()
199     pieces = Split(revision, ".")
200     swMajor = CLng(pieces(0))
201     version = CStr(CLng(pieces(0)) + 1992)
202     build = "0"
203     If UBound(pieces) > 0 Then
204         build = pieces(1)
205         For i = 2 To UBound(pieces)
206             build = build & "-" & pieces(i)
        Next i
    End If
209     target = OUTPUT_FOLDER
210     Set fs = CreateObject("Scripting.FileSystemObject")
211     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
214         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
216         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
219     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
221     folder = fs.BuildPath(target, root)
222     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
224     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
225         attempt = attempt + 1
226         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
228         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
231     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
233     oldStep = app.GetUserPreferenceIntegerValue(78)
234     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
236     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
237     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
239     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
240     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
241     Set skipBuilt = CreateObject("Scripting.Dictionary")
242     runBuild = build
243     runVersion = version
244     ScanCrashes target, root, folder, version, build
245     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
246         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
248         FindBuilt target, root, version, build
249         ResolveSkips folder
    End If
251     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
253         If skipBuilt.Exists(DesignId(i)) Then
254             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
256             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
259     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
261     Set shellApp = CreateObject("WScript.Shell")
262     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
266     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
267     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
268     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
270     AppendLog folder, "setup", "finish", 0, 0, finishText
271     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
272     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
275     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
276     On Error Resume Next
277     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
278     Resume Cleanup
Cleanup:
280     On Error Resume Next
281     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
283     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
284     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
285     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
287     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
288     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
289     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
291     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
292     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
293     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
295     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
296     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
297     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
299     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
300     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
301     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
302     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
304     If Len(finalMessage) > 0 Then
305         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
309         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
310         Err.Clear
311         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
316     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
321     noun = "recipes"
322     If total = 1 Then noun = "recipe"
323     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
324     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
334     On Error GoTo Failed
335     Set doc = Nothing
336     Set loadedDocs = Nothing
337     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
338     attemptErrorsSaved = False
339     started = Timer
340     identity = DesignId(index)
341     currentIdentity = identity
342     Set mitigations = CreateObject("Scripting.Dictionary")
343     Set primaryFailures = CreateObject("Scripting.Dictionary")
344     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
345     matrixLogged = False
346     drivenCount = 0
347     Set widthDimension = Nothing
348     apiInputs = "": callInputs = ""
349     stepLabel = identity & ": preflight"
350     status = "failed"
351     files = "[]"
352     currentFolder = folder
353     message = Unsupported(index)
354     If Len(message) = 0 Then message = MissingDependency(index, folder)
355     If Len(message) = 0 Then message = VersionGate(index, major)
356     If major < 26 Then message = "needs SolidWorks 2018+"
357     If Len(message) > 0 Then
358         status = "not_scripted"
359         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
362     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
363         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
364         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
365         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
367         AttemptDesign index, folder, True
368         ClearMarker folder
369         status = "ok"
370         files = attemptFiles
    Else
372         RunProbes index, folder, started, status, message, files
    End If
374     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
377     ClearMarker folder
378     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
379     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
380     status = "failed"
381     files = "[]"
382     Resume Finished
Finished:
384     On Error GoTo ReportFailed
385     priorRows = resultRows
386     If Len(priorRows) > 0 Then priorRows = priorRows & ","
387     GoSub PersistRow
388     On Error GoTo CleanupFailed
389     EndEntity
390     If status <> "ok" Then
391         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
393         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
395         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
397         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
399         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
401         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
403     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
405         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
407         app.CloseDoc doc.GetTitle()
    End If
409     Set doc = Nothing
410     If Not loadedDocs Is Nothing Then
411         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
413             app.CloseDoc CStr(title)
        Next title
    End If
416     Set loadedDocs = Nothing
417     On Error GoTo ReportFailed
418     GoSub PersistRow
419     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
420     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
423     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
424     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
425     status = "failed"
426     files = "[]"
427     GoSub PersistRow
428     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
431     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
433     elapsed = Timer - started
434     If elapsed < 0 Then elapsed = elapsed + 86400#
435     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
439     If CandidateCount(index) > 0 And status <> "not_scripted" Then
440         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
442     resultRow = resultRow & "}"
443     resultRows = priorRows & resultRow
444     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
445     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
450     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
452     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
454     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
456     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
458     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
460     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
462     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
468     i = 1
469     Do While i <= Len(row)
470         c = Mid$(row, i, 1)
471         If c = "{" Then
472             depth = depth + 1
        ElseIf c = "}" Then
474             depth = depth - 1
        ElseIf c = Chr$(34) Then
476             token = ""
477             i = i + 1
478             Do While i <= Len(row)
479                 c = Mid$(row, i, 1)
480                 If c = "\" Then
481                     i = i + 1
482                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
484                     Exit Do
                Else
486                     token = token & c
                End If
488                 i = i + 1
            Loop
490             j = i + 1
491             Do While j <= Len(row) And Mid$(row, j, 1) = " "
492                 j = j + 1
            Loop
494             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
495             If isKey And token = key Then
496                 j = j + 1
497                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
498                     j = j + 1
                Loop
500                 If Mid$(row, j, 1) = Chr$(34) Then
501                     j = j + 1
502                     Do While j <= Len(row)
503                         c = Mid$(row, j, 1)
504                         If c = "\" Then
505                             j = j + 1
506                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
508                             Exit Do
                        Else
510                             JsonRowValue = JsonRowValue & c
                        End If
512                         j = j + 1
                    Loop
                End If
515                 Exit Function
            End If
        End If
518         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
526     Set fs = CreateObject("Scripting.FileSystemObject")
527     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
529     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
531         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
533             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
534                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
536                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
537                 depth = 0: inString = False
538                 For i = 1 To Len(text)
539                     c = Mid$(text, i, 1)
540                     If inString Then
541                         If c = "\" Then
542                             i = i + 1
                        ElseIf c = Chr$(34) Then
544                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
547                         inString = True
                    ElseIf c = "{" Then
549                         depth = depth + 1
550                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
552                         depth = depth - 1
553                         If depth = 0 Then
554                             row = Mid$(text, start, i - start + 1)
555                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
557                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
564     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
571     shown = IIf(Len(candidate) > 0, candidate, "-")
572     channel = FreeFile
573     Open folder & "\inprogress.txt" For Output As #channel
574     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
575     Close #channel
576     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
581     On Error Resume Next
582     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
584     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
585     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
594     Set crashedUnits = CreateObject("Scripting.Dictionary")
595     Set fs = CreateObject("Scripting.FileSystemObject")
596     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
598     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
600         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
602             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
604             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
605             found = False
    stepLabel = currentIdentity & ": FileExists"
607             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
609                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
611                 fs.MoveFile markerPath, knownPath
612                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
614                 fresh = False: found = True
            End If
616             If found Then
617                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
618                 channel = FreeFile
619                 Open knownPath For Input As #channel
620                 Do While Not EOF(channel)
621                     Line Input #channel, textLine
622                     fields = Split(textLine, vbTab)
623                     If UBound(fields) >= 1 Then
624                         sameBuild = True
625                         If UBound(fields) >= 3 Then
626                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
628                         If UBound(fields) >= 4 Then
629                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
632                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
633                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
635                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
636                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
638                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
642                 Close #channel
            End If
        End If
    Next sub1
646     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
652     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
654         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
656     If found = 0 Then
657         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
658         Exit Sub
    End If
660     Do
661         changed = False
662         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
664             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
665                 parts = Split(DependencyIds(i), ",")
666                 For k = 0 To UBound(parts)
667                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
669                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
671                         skipBuilt.Remove dependency
672                         rebuilt = rebuilt & " " & dependency
673                         found = found - 1
674                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
680     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
681     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
685     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
690     currentIdentity = identity
691     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
693     If Len(resultRows) > 0 Then resultRows = resultRows & ","
694     resultRows = resultRows & row
695     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
696     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
701     needle = """status"":" & Quote(status) & ",""error"""
702     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
710     identity = currentIdentity
711     BeginUnit folder, identity, probeCandidate
712     matrixLogged = False
713     drivenCount = 0
714     Set widthDimension = Nothing
715     probeNote = ""
716     Set refs = CreateObject("Scripting.Dictionary")
717     Set components = CreateObject("Scripting.Dictionary")
718     Set stateChecks = New Collection
719     Set loadedDocs = New Collection
720     Set lastFeature = Nothing
721     If IsDrawing(index) Then
722         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
724         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
726         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
727         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
728         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
730         loadedDocs.Add model.GetTitle()
    Else
732         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
735     Set doc = app.NewDocument(template, 0, 0#, 0#)
736     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
738     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
740     attemptOldErrors = doc.ShowFeatureErrorDialog
741     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
743     doc.ShowFeatureErrorDialog = False
744     BuildDesign index
745     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
747         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
749     VerifyEquations
750     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
751     Set fs = CreateObject("Scripting.FileSystemObject")
752     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
753     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
754     attemptFiles = "[]"
755     If Not saveResult Then Exit Sub
756     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
758     SaveFile fs.BuildPath(folder, native)
759     If IsDrawing(index) Then
760         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
762         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
764         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
766         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
769     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
771         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
773         app.CloseDoc doc.GetTitle()
774         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
776         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
778     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
784     On Error GoTo Failed
785     helixStartKnown = False
786     helixEndKnown = False
787     AttemptDesign index, folder, saveResult
788     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
791     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
792     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
798     On Error GoTo Failed
799     If doc Is Nothing Then entityModeSaved = False
800     EndEntity
801     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
803         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
805         app.CloseDoc doc.GetTitle()
    End If
807     Set doc = Nothing
808     attemptErrorsSaved = False
809     If Not loadedDocs Is Nothing Then
810         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
812             app.CloseDoc CStr(title)
        Next title
    End If
815     Set loadedDocs = Nothing
816     Exit Sub
Failed:
818     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
819     Set doc = Nothing
820     Set loadedDocs = Nothing
821     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
826     Set fs = CreateObject("Scripting.FileSystemObject")
827     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
829         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
835     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
836     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
837     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
846     count = CandidateCount(index)
847     probesJson = ""
848     probeKept = ""
849     status = "failed"
850     For k = 1 To count
851         itemName = CandidateName(index, k)
852         elapsed = Timer - started
853         If elapsed < 0 Then elapsed = elapsed + 86400#
854         If kept And elapsed > PROBE_SECONDS Then
855             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
856             entry = ProbeEntry(itemName, False, failure, "")
857             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
859             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
860             entry = ProbeEntry(itemName, False, failure, "")
861             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
862             If Len(summary) > 0 Then summary = summary & " | "
863             summary = summary & itemName & ": " & failure
        Else
865             probeCandidate = itemName
866             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
868                 Set mitigations = CreateObject("Scripting.Dictionary")
869                 Set primaryFailures = CreateObject("Scripting.Dictionary")
870                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
872             failure = TryAttempt(index, folder, Not kept)
873             ReleaseAttempt folder
874             ClearMarker folder
875             probeCandidate = ""
876             If Len(failure) = 0 Then
877                 entry = ProbeEntry(itemName, True, "", probeNote)
878                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
879                 If Not kept Then
880                     kept = True
881                     probeKept = Left$(itemName, 60)
882                     files = attemptFiles
883                     Set keptMitigations = mitigations
884                     Set keptPrimary = primaryFailures
885                     Set keptFallback = fallbackSuccesses
                End If
            Else
888                 If IsPlaneCandidate(itemName) Then
889                     entry = ProbeEntry(itemName, False, failure, probeNote)
                Else
891                     entry = ProbeEntry(itemName, False, failure, "")
                End If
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

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2239     bodies = SolidBodies()
2240     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2242         properties = body.GetMassProperties(1#)
2243         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2245     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2251     bodies = SolidBodies()
2252     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2254         properties = body.GetMassProperties(1#)
2255         total = total + CDbl(properties(LBound(properties) + 3))
2256         For i = 0 To 2
2257             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2260     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2261     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2268     direction(axisIndex) = side
2269     bodies = SolidBodies()
2270     first = True
2271     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2273         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2274         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2279         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2280         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2286     measured = MeasuredVolume()
2287     tolerance = 0.0001 * Abs(expected)
2288     If tolerance < 0.05 Then tolerance = 0.05
2289     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2290     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2295     measured = MeasuredExtreme(axisIndex, side)
2296     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2297     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2298     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2303     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2304     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2305     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2310     Set feature = FindFeature("SheetMetal")
2311     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2313     Set sheetData = feature.GetDefinition()
2314     Require sheetData, "Sheet-Metal feature data unavailable"
2315     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2320             Set allowance = sheetData.GetCustomBendAllowance()
2321             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2323             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2325             measured = allowance.KFactor
    End Select
2327     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2328     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2332     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2333     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2339     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2341         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2342         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2344         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2346         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2349     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2351     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2352     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2362     baseRoute = ""
2363     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2364     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2365     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2367     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2368     If Not feature Is Nothing Then
2369         baseRoute = "insert"
2370         Set BaseFlangeFeature = feature
2371         Exit Function
    End If
2373     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2377     RecordMitigation "baseflange-doc-example", True, True
2378     PrepareBaseFlange profileFeature, kFactor, False
2379     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2381     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2382     If Not feature Is Nothing Then
2383         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2385         Set sheet = FindFeature("SheetMetal")
2386         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2388         Set sheetData = sheet.GetDefinition()
2389         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2391         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2393         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2395         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2397         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2399         sheetData.ReleaseSelectionAccess
2400         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2401         baseRoute = "insert"
2402         Set BaseFlangeFeature = feature
2403         Exit Function
    End If
2405     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2407     RecordMitigation "baseflange-featuredata", True, True
2408     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2409     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2411     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2412     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2414     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2416     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2419     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2421         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2423         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2426         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2429     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2431     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2433     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2435     Set feature = doc.FeatureManager.CreateFeature(baseData)
2436     If Not feature Is Nothing Then
2437         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2438         baseRoute = "featuredata"
2439         Set BaseFlangeFeature = feature
2440         Exit Function
    End If
2442     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2443     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2449     Set flange = FindFeature("SMBaseFlange")
2450     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2452     Set baseFlangeData = flange.GetDefinition()
2453     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2455     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2456     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2458         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2460         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2463         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2465         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2468     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2470     baseFlangeData.ReleaseSelectionAccess
2471     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2472     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2477     near = MeasuredExtreme(axisIndex, -side)
2478     far = MeasuredExtreme(axisIndex, side)
2479     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2480         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2482         BaseFlangeSide = "wrong"
    Else
2484         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2489     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2494     doc.EditUndo2 1
2495     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2504     Set profileFeature = lastFeature
2505     Require profileFeature, "Base flange profileFeature sketch missing"
2506     origin = planeOffset * 1000#
2507     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2509     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2510     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2511     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2512     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2514         RecordMitigation "baseflange-thicken-reverse", True, True
2515         BaseFlangeUndo
2516         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2517         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2518         If verdict = "ok" Then
2519             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2521             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2524             RecordMitigation "baseflange-reverse-direction", True, True
2525             BaseFlangeUndo
2526             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2527             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2528             If verdict = "ok" Then
2529                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2531                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2534                 RecordMitigation "baseflange-modify-reverse", True, True
2535                 BaseFlangeUndo
2536                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2537                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2538                 For Each member In Array("ReverseThickness", "ReverseDirection")
2539                     If verdict = "ok" Then Exit For
2540                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2541                     FlipBuiltBaseFlange CStr(member), tried
2542                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2543                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2544                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2545                         FlipBuiltBaseFlange CStr(member), tried
2546                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2549                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2550                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2554     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2555     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2564     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2566     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2567     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2569     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2571     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2573     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2575     Set profileSketch = doc.SketchManager.ActiveSketch
2576     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2578     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2579     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2580     If IsArray(spanStart) Then
2581         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2582         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2583         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2587         doc.ClearSelection2 True
2588         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2590         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2592         segments = profileSketch.GetSketchSegments()
2593         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2594         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2596         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2598         Set endPoint = profileLine.GetEndPoint2()
2599         Require startPoint, "Converted flange edge has no start point"
2600         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2602         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2604         pb = Array(endPoint.X, endPoint.Y, 0#)
2605         count = 4
    End If
2607     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2608     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2609     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2610     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2611     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2612     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2613     For i = 0 To count - 2
2614         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2615         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2617         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2618         EndEntity
2619         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2624     doc.SketchManager.InsertSketch True
2625     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2629     Set flangeEdges(0) = edge
2630     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2631     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2639     ReDim edges(count - 1)
2640     ReDim sketches(count - 1)
2641     For i = 0 To count - 1
2642         Set edges(i) = flangeEdges(i)
2643         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2646     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2647     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2648     edgeList = edges
2649     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2651     result = flangeData.AddEdges(edgeList, sketchList)
2652     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2654     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2656     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2658     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2660     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2662     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2664     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2666     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2668     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2670     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2672     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2673     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2675         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2677         flangeData.UseReliefRatio = (reliefMode = 1)
2678         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2680             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2683             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2685             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2689     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2690     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2692     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2693     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2695     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2696     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2697         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2699     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2705     If reliefType = swCornerCircularRelief Then
2706         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2708         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2710         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2712         kept = cornerItem.SlotLength
    Else
2714         Exit Sub
    End If
2716     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2723     lengthMode = probeCandidate
2724     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2725     MultiEdgeLength = height
2726     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2727     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2728     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2738     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2742     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2743     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2745     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2747     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2748     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2752         RecordMitigation "corner-relief-body-scope", True, True
2753         bodyList = SolidBodies()
2754         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2755         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2757         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2759         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2760         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2761         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2762         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2764         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2765         If reliefError = swCornerReliefError_InvalidBody Then
2766             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2768             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2769             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2771             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2773         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2775     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2776     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2777     For index = LBound(corners) To UBound(corners)
2778         Set cornerItem = corners(index)
2779         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2781             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2783             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2785             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2790     For index = LBound(corners) To UBound(corners)
2791         Set cornerItem = corners(index)
2792         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2795     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2796     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2797     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2807     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2809     b = edge.GetEndVertex().GetPoint()
2810     length = PointDistance(a, b)
2811     If kind = "width" Then
2812         If PointDistance(corner, b) < 0.000000001 Then
2813             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2815             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2817         startAt = firstValue: endAt = firstValue + secondValue
    Else
2819         k = 0
2820         For i = 1 To 2
2821             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2823         If b(k) < a(k) Then
2824             swap = a: a = b: b = swap
        End If
2826         startAt = firstValue: endAt = length - secondValue
    End If
2828     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2829     For i = 0 To 2
2830         unit(i) = (b(i) - a(i)) / length
2831         startPoint(i) = a(i) + unit(i) * startAt
2832         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2834     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2841     first = LBound(matrix)
2842     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2843     length = Sqr(du * du + dv * dv)
2844     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2845     nu = -dv / length: nv = du / length
2846     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2847     If component * side < 0 Then
2848         nu = -nu: nv = -nv: component = -component
    End If
2850     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2851     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2862     candidate = probeCandidate
2863     If Len(candidate) = 0 Then candidate = "reverse-false"
2864     reverseSide = (Right$(candidate, 12) = "reverse-true")
2865     before = MeasuredExtreme(hemAxis, 1)
2866     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2867     target(0) = x: target(1) = y: target(2) = z
2868     If Left$(candidate, 15) = "edge-other-face" Then
2869         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2872     doc.ClearSelection2 True
2873     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2874     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2876     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2877     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2879     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2880     after = MeasuredExtreme(hemAxis, 1)
2881     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2882     added = volumeAfter - volumeBefore
2883     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2884     If added < 0.001 Then
2885         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2886         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2888     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2889     middle = before - thickness * 1000# / 2#
2890     delta = centroid - middle
2891     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2892     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2893     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2894     probeNote = noteText
2895     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2900     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2901     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2902         RecordMitigation "hem-edge-at-flange-top", False, True
2903         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2908     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2918     matrix = view.ModelToViewTransform.ArrayData
2919     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2920     first = LBound(matrix)
2921     For i = 0 To 5
2922         ones = 0
2923         zeros = 0
2924         For j = 0 To 2
2925             If i < 3 Then
2926                 value = CDbl(matrix(first + 3 * i + j))
            Else
2928                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2930             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2931             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2933         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2935     For i = 0 To 2
2936         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2943     first = LBound(matrix)
2944     For j = 0 To 2
2945         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2947     For i = 0 To 2
2948         For j = 0 To 2
2949             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2952     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2956     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2964     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2969     For i = 0 To 2
2970         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2972     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2978     stored = record(key)
2979     If convert = 0 Then
2980         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2982         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2993     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2995     matrix = view.ModelToViewTransform.ArrayData
2996     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2998     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2999     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3000     Set found = New Collection
3001     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3003         Set curve = entity.GetCurve()
3004         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3006             If curve.IsLine() Then
3007                 Set record = CreateObject("Scripting.Dictionary")
3008                 record("kind") = "line"
3009                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3011                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3013                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3015                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3018                 parameters = curve.CircleParams
3019                 Set record = CreateObject("Scripting.Dictionary")
3020                 record("kind") = "circle"
3021                 Set record("entity") = entity
3022                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3024                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3029     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3030     chosen = -1
3031     For convert = 0 To 1
3032         ok = True
3033         For Each record In found
3034             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3035             If record("kind") = "line" Then
3036                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3039         If ok Then
3040             chosen = convert
3041             Exit For
        End If
    Next convert
3044     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3045     spaceName = IIf(chosen = 0, "model", "view")
3046     For Each record In found
3047         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3048         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3050     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3056     For Each record In records
3057         If record("kind") = "line" Then
3058             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3059                 Set PlanSingle = record
3060                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3069     For Each record In records
3070         If record("kind") = "circle" Then
3071             If NearFlat(record("a"), point) Then
3072                 Set PlanReference = record
3073                 Exit Function
            End If
        End If
    Next record
3077     For Each record In records
3078         If record("kind") = "line" Then
3079             a = record("a")
3080             b = record("b")
3081             runX = b(0) - a(0)
3082             runY = b(1) - a(1)
3083             size = Sqr(runX * runX + runY * runY)
3084             If size > 0.000000001 Then
3085                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3086                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3087                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3088                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3089                         Set PlanReference = record
3090                         Exit Function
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
3102     dx = second(0) - first(0)
3103     dy = second(1) - first(1)
3104     length = Sqr(dx * dx + dy * dy)
3105     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3106     Set lineRecord = PlanSingle(records, first, second)
3107     If Not lineRecord Is Nothing Then
3108         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3110         DimensionPlan.Add lineRecord
3111         Exit Function
    End If
3113     Set one = PlanReference(records, first, dx / length, dy / length)
3114     Set two = PlanReference(records, second, dx / length, dy / length)
3115     If one Is Nothing Or two Is Nothing Then Exit Function
3116     If one Is two Then Exit Function
3117     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3119     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3121     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3125     On Error GoTo Failed
3126     Pick entity, appendSelection, 0
3127     TryPick = True
3128     Exit Function
Failed:
3130     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3137     doc.ClearSelection2 True
3138     If source Is Nothing Then
3139         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3141         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3144         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3146         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3148         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3150     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3154     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3155         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3157         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3159         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3161         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3162         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3164     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3170     For Each record In plan
3171         If Len(kinds) > 0 Then kinds = kinds & "+"
3172         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3175     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3177     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3179     doc.ClearSelection2 True
3180     Set pickView = view
3181     i = 0
3182     For Each record In plan
3183         If Not TryPick(record("entity"), i > 0) Then
3184             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3186             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3187             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3189         i = i + 1
    Next record
3191     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3193     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3195     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3197     Set display = doc.AddDimension2(textX, textY, 0#)
3198     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3200     Set dimensionValue = display.GetDimension2(0)
3201     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3203     measured = dimensionValue.SystemValue / 0.001
3204     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3206     doc.ClearSelection2 True
3207     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3213     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3215     Set view = drawingInterface.GetFirstView()
3216     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3218         Set display = view.GetFirstDisplayDimension5()
3219         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3221             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3222             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3224             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3226             If seen.Exists(key) Then
3227                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3230                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3233             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3236         Set view = view.GetNextView()
    Loop
3238     For i = LBound(expected) To UBound(expected)
3239         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3241         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3242         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3244             seen.Remove key
        Else
3246             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3250     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3251     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3262     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3264     Set sheetObject = drawingInterface.GetCurrentSheet()
3265     Require sheetObject, "The new drawing has no current sheet"
3266     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3268     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3269     labels = Array("base", "vertical", "beside")
3270     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3271     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3272     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3273     For k = 0 To 2
3274         Set activeView = views(k)
3275         axes(k) = ViewDrop(activeView)
3276         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3278         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3280     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3281     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3282     ReDim expected(UBound(dims))
3283     For index = 0 To UBound(dims)
3284         dimensionItem = dims(index)
3285         expected(index) = CDbl(dimensionItem(0))
3286         chosenView = -1
3287         For k = 0 To 2
3288             If Not cacheDone(k) Then
3289                 Set activeView = views(k)
3290                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3291                 cacheDone(k) = True
            End If
3293             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3294             If Not plan Is Nothing Then
3295                 chosenView = k
3296                 Exit For
            End If
        Next k
3299         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3300         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3302         outline = activeView.GetOutline()
3303         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3304         text = ""
    stepLabel = currentIdentity & ": Count"
3306         For k = 0 To plan.Count - 1
3307             If k > 0 Then text = text & " + "
3308             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3311         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3313     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3320     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3322     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3323     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3325     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3326     If Err.Number = 0 Then SaveFile path
3327     failureNumber = Err.Number
3328     failure = Err.Description
3329     failingStep = stepLabel
3330     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3332     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3333     stepLabel = failingStep
3334     On Error GoTo 0
3335     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3336     stepLabel = currentIdentity & ": DXF file check"
3337     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3339     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3341     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3343     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3348     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3349     Set BreakCornerFeature = NewestFeature()
3350     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3352     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3358     Set FoldedFlatPattern = FindFeature("FlatPattern")
3359     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3361     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3362     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3363     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3375     along = distance: across = distance * Tan(angle)
3376     If wantFlipped Then
3377         wanted = across: other = along
    Else
3379         wanted = along: other = across
    End If
3381     flipBit = wantFlipped
3382     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3384         doc.ClearSelection2 True
3385         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3386         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3388         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3389         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3390         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3392         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3393         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3394         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3395         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3396         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3398         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3400         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3402         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3403         flipBit = Not flipBit
    Next attempt
3405     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3406     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3413     RecordMitigation "fillet3-variable-doc-example", True, True
3414     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3416     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3418         doc.ClearSelection2 True
3419         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3422     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3423     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3434     RecordMitigation "fillet-variable-featuredata", True, True
3435     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3436     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3437     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3439     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3441     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3442     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3444     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3445     Set edgeArray(0) = edge
3446     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3448     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3450     count = filletData.FilletItemsCount
3451     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3453         RecordMitigation "fillet-variable-access-selections", True, True
3454         firstCount = count
3455         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3456         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3458         accessed = filletData.AccessSelections(doc, Nothing)
3459         failureNumber = Err.Number
3460         failure = Err.Description
3461         Err.Clear
3462         On Error GoTo 0
3463         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3467             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3468             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3470         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3472         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3474         count = filletData.FilletItemsCount
3475         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3477             If accessed Then filletData.ReleaseSelectionAccess
3478             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3480         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3483     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3485     Set ends(1) = edge.GetEndVertex()
3486     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3488         Set filletItem = filletData.GetFilletItemAtIndex(index)
3489         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3490         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3492         point = filletItem.GetPoint()
3493         failure = Err.Description
3494         If Err.Number <> 0 Then point = Empty
3495         Err.Clear
3496         On Error GoTo 0
3497         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3498         matched = -1
3499         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3501             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3503         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3504         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3505         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3507         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3510     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3512     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3513     If VariableFilletFeatureData Is Nothing Then
3514         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3516         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 11 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin). Every route of the rounds 3-8 died at
    ' ISimpleFilletFeatureData2.AccessSelections on SolidWorks 2026; these avoid it, or call it on the feature's own data.
    Dim filletData As Object, feature As Object, edgeArray(0) As Object, edgeList As Variant
    Dim options As Long, count As Long, chosen As String
    Dim startRadius As Double, endRadius As Double
3526     chosen = probeCandidate
3527     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3528     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius))
3529     Set edgeArray(0) = edge
3530     edgeList = edgeArray
3531     If chosen = "fillet3-no-uniform-flag" Or chosen = "featurefillet-newer-api" Then
        ' Options Propagate|AttachEdges|KeepFeatures (193): UniformRadius (2, in the doc example route) is for constant radii.
3533         options = 1 Or 64 Or 128 Or straight
3534         Pick edge, False, 1
3535         callInputs = callInputs & " options=" & CStr(options) & " R1(m)=" & NumberList(Array(startRadius))
3536         If chosen = "fillet3-no-uniform-flag" Then
    stepLabel = currentIdentity & ": FeatureFillet3"
3538             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Else
    stepLabel = currentIdentity & ": FeatureFillet"
3541             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        End If
3543         probeNote = chosen & ": options " & CStr(options) & ", Ftyp VariableRadius, " & IIf(feature Is Nothing, "no feature", "a feature")
3544         Set VariableFilletCandidate = feature
3545         Exit Function
    End If
3547     If chosen = "featuredata-no-access" Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3549         Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3550         If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3552         If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3554         filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3556         filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": Edges"
3558         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3560         count = filletData.FilletItemsCount
3561         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Edges, no AccessSelections"
3562         If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge without AccessSelections; two end-vertex items expected (" & callInputs & ")"
3563         AssignFilletRadii filletData, edge, startRadius, endRadius
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3565         Set feature = doc.FeatureManager.CreateFeature(filletData)
3566         probeNote = "featuredata-no-access: " & callInputs
3567         Set VariableFilletCandidate = feature
3568         Exit Function
    End If
3570     Err.Raise 5, , "Unknown variable fillet candidate " & chosen
End Function

Private Sub AssignFilletRadii(ByVal filletData As Object, ByVal edge As Object, ByVal startRadius As Double, ByVal endRadius As Double)
    ' SetRadius on the two end-vertex fillet items; the item to vertex mapping is checked, never assumed.
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadii(1) As Double, matched As Long, k As Long, index As Long
    Dim assigned(1) As Boolean, failure As String
    stepLabel = currentIdentity & ": GetStartVertex"
3578     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3580     Set ends(1) = edge.GetEndVertex()
3581     endRadii(0) = startRadius: endRadii(1) = endRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3583     For index = 0 To filletData.FilletItemsCount - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3585         Set filletItem = filletData.GetFilletItemAtIndex(index)
3586         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3587         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3589         point = filletItem.GetPoint()
3590         failure = Err.Description
3591         If Err.Number <> 0 Then point = Empty
3592         Err.Clear
3593         On Error GoTo 0
3594         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3595         matched = -1
3596         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3598             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3600         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3601         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3602         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3604         filletData.SetRadius filletItem, endRadii(matched)
    Next index
3606     callInputs = callInputs & "; radii set start,end=" & NumberList(Array(startRadius, endRadius))
End Sub

Private Function YesNo(ByVal value As Boolean) As String
3610     If value Then
3611         YesNo = "True"
    Else
3613         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3622     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3624     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3626     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3627     If selected Or after = before + 1 Then
3628         If Not selected Then
3629             RecordMitigation "feature-select2-false-but-selected", True, True
3630             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3632         Exit Sub
    End If
3634     If Len(byNameType) > 0 Then
3635         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3637         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3639         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3640             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3641             Exit Sub
        End If
    End If
3644     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3650     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3651     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3653         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3655         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3657         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3658         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3659         If grew = 1 Then
3660             If i > 0 Then
3661                 RecordMitigation "start-point-select-type", True, True
3662                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3664             SelectStartPoint = CStr(kinds(i))
3665             Exit Function
        End If
    Next i
3668     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3674     If candidate Is Nothing Then
3675         Set made = NewestFeature()
    Else
3677         Set made = candidate
    End If
3679     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3681     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3683     shown = made.Name
3684     For Each piece In Split(LCase$(wanted), "|")
3685         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3687     If shown = beforeName Or Not found Then
3688         stepLabel = currentIdentity & ": " & apiName
3689         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3691     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3696     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3698     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3702     If returned Then Exit Sub
3703     RecordMitigation "variable-helix-call-returned-false", False, True
3704     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3712     Set helixData = helix.GetDefinition()
3713     If helixData Is Nothing Then
3714         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3715         Exit Sub
    End If
3717     pitchCount = "n/a"
3718     If wantVariable Then
3719         pitchCount = "unreadable"
3720         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3722         pitchCount = CStr(helixData.PitchCount)
3723         If Err.Number <> 0 Then pitchCount = "unreadable"
3724         Err.Clear
3725         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3728     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3730     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3735     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3736     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3738         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3740     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3742         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3744     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3746         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3748     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3749     If wantVariable And IsNumeric(pitchCount) Then
3750         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3752     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3759     doc.ClearSelection2 True
3760     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3761     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3763     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3764     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3765     HelixReadBack made, expected, label, False, 0
3766     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3775     chosen = probeCandidate
3776     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3777     byHeight = (Left$(chosen, 12) = "height-pitch")
3778     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3780     doc.ClearSelection2 True
3781     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3782     beforeName = NewestName()
3783     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3785     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3787     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3788     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3789         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3790         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3792         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3795     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3796     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3797     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3798     Set BuildVariableHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3803     IsVariableCandidate = (itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3812     Set reference = curveFeature.GetSpecificFeature2()
3813     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3815     Set firstEdge = reference.GetFirstSegment()
3816     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3818     Set curveObject = firstEdge.GetCurve()
3819     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3821     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3823     values = curveObject.Evaluate2(startParameter, 1)
3824     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3825     first = LBound(values)
3826     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3827     For i = 0 To 2
3828         helixStart(i) = CDbl(values(first + i))
3829         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3831     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3832     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3833     For i = 0 To 2
3834         helixTangent(i) = helixTangent(i) / length
    Next i
3836     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3843     Set reference = curveFeature.GetSpecificFeature2()
3844     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3846     Set edge = reference.GetFirstSegment()
3847     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3848     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3850         count = reference.GetSegmentCount()
3851         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3853             Set edge = reference.GetNextSegment()
3854             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3857     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
3864     helixEndKnown = False
3865     On Error GoTo Unavailable
3866     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
3868     Set curveObject = lastEdge.GetCurve()
3869     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3871     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3873     values = curveObject.Evaluate2(endParameter, 1)
3874     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
3875     first = LBound(values)
3876     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
3877     For i = 0 To 2
3878         helixEnd(i) = CDbl(values(first + i))
3879         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
3881     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
3882     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
3883     For i = 0 To 2
3884         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
3886     helixEndKnown = True
3887     Exit Sub
Unavailable:
3889     helixEndKnown = False
3890     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
3897     Set edge = CurveEdge(curveFeature, wantEnd)
3898     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
3900         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
3903         Set vertex = edge.GetStartVertex()
    End If
3905     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3907     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3909     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3911     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3913     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3915     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
3916     If wantEnd Then
3917         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
3919         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
3927     If PlaneHas("path-by-name") Then
3928         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
3930         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3933     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3934     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3936         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3938         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
3939         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3942         Set reference = curveFeature.GetSpecificFeature2()
3943         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
3945         count = reference.GetSegmentCount()
3946         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
3948         Set edge = reference.GetFirstSegment()
3949         For i = 1 To count
3950             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3952             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3954             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3956             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
3958             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3961         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
3962         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
3964         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
3973     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3975         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
3977     SelectSweepPath curveFeature
3978     If PlaneHas("circular-profile") Then
3979         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
3981         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3984         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
3985         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
3987         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
3989         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
3991         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
3993         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
3995         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3997         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4000         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4002     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4003         DiagEndFaces
4004         NoteProbe
    End If
4006     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4012     baseName = itemName
4013     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4014     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4019     PlaneBase = ""
4020     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4021     PlaneBase = probeCandidate
4022     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4027     PlaneHas = False
4028     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4033     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4038     For i = LBound(values) To UBound(values)
4039         If i > LBound(values) Then text = text & ","
4040         text = text & NoteNumber(CDbl(values(i)))
    Next i
4042     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4048     first = LBound(matrix)
4049     scaleFactor = CDbl(matrix(first + 12))
4050     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4051     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4052     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4053     For i = 0 To 2
4054         For j = 0 To 2
4055             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4058     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4062     diagLengthKnown = False
4063     diagLength = 0#
4064     diagEdges = 0
4065     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4066     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4074     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4075     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4076     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4077     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4078     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4079     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4080     text = text & " pierce=" & diagPierceText
4081     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4088     diagLengthKnown = False
4089     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4091     Set reference = curveFeature.GetSpecificFeature2()
4092     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4094     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4096     Set edge = reference.GetFirstSegment()
4097     For i = 1 To edgeCount
4098         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4100         Set curve = edge.GetCurve()
4101         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4103         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4105         total = total + curve.GetLength3(lowParameter, highParameter)
4106         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4108         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4110     diagLength = total * 1000#
4111     diagEdges = edgeCount
4112     diagLengthKnown = True
4113     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4115     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4122     diagCentreText = ""
4123     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4125     Set centrePoint = circleSegment.GetCenterPoint2()
4126     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4128     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4130     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4132     sz = centrePoint.Z
4133     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4135     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4136     If Err.Number <> 0 Then GoTo Finish
4137     If Not MatrixUsable(matrix) Then GoTo Finish
4138     model = MatrixInversePoint(matrix, sx, sy, sz)
4139     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4140     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4142     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4148     diagFacesText = ""
4149     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4151     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4152     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4153     For i = LBound(bodies) To UBound(bodies)
4154         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4156         faces = body.GetFaces()
4157         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4158         For j = LBound(faces) To UBound(faces)
4159             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4161             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4163                 box = face.GetBox()
4164                 If Err.Number = 0 And IsArray(box) Then
4165                     first = LBound(box)
4166                     count = count + 1
4167                     If count <= 3 Then
4168                         If Len(text) > 0 Then text = text & ";"
4169                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4172                 Err.Clear
            End If
4174             Err.Clear
        Next j
    Next i
4177     diagFacesText = text
4178     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4180     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4185     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4192     doc.SketchManager.Insert3DSketch True
4193     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4194     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4196     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4197     EndEntity
4198     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4200     doc.SketchManager.Insert3DSketch True
4201     Set sketchFeature = NewestFeature()
4202     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4204     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4206     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4208     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4210     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4218     DiagReset
4219     CurveStart curveFeature
4220     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4221     note = ""
4222     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4223     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4225     CurveEnd curveFeature
4226     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4227     DiagCurveLength curveFeature
4228     chosen = PlaneBase()
4229     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4231     doc.ClearSelection2 True
4232     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4233     first = swRefPlaneReferenceConstraint_Perpendicular
4234     second = swRefPlaneReferenceConstraint_Coincident
4235     If chosen = "origin-on-curve" Then
4236         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4237         second = 0
4238         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4240         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4242         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4244         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4246     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4247     NoteProbe
4248     summary = SelectionSummary()
4249     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4251     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4252     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4253     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4258     If helixStartKnown Then
4259         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4261         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4269     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4271     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4272     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4273     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4274     first = LBound(matrix)
4275     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4276     If dotValue > 1# Then dotValue = 1#
4277     If dotValue < 0.000000000001 Then
4278         angle = 1.5707963267949
    Else
4280         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4282     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4284     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4285     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4286     NoteProbe
4287     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4290         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4291         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4292         If dotValue > 1# Then dotValue = 1#
4293         If dotValue < 0.000000000001 Then
4294             farAngle = 1.5707963267949
        Else
4296             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4298         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4300         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4301             RecordMitigation "profile-plane-through-curve-end", True, True
4302             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4303             For i = 0 To 2
4304                 helixStart(i) = helixEnd(i)
4305                 helixTangent(i) = helixEndTangent(i)
            Next i
4307             localValues = farValues
4308             angle = farAngle
4309             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4312     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4313     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4319     doc.ClearSelection2 True
4320     sketchPlane = "on_plane"
4321     Require planeFeature, "Profile plane was not built"
4322     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4324     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4326     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4331     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4332     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4333     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4340     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4342         diagPierceText = "off"
4343         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4344         Exit Sub
    End If
4346     diagPierceText = "on"
4347     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4349     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4351     Set centrePoint = circleSegment.GetCenterPoint2()
4352     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4354     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4356     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4358     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4360     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4362     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4363     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4365     doc.SketchAddConstraints "sgATPIERCE"
4366     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4367     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4369     doc.ClearSelection2 True
4370     Exit Sub
Skipped:
4372     reason = Err.Description
4373     On Error Resume Next
4374     RecordMitigation "pierce-relation-skipped", True, True
4375     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4376     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4378     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4382     Select Case index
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
4494     Select Case index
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
4606     Select Case index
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
4618     Select Case index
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
4730     checkFailures = ""
4731     checkReport = ""
4732     Select Case index
        Case 0
4734             ExpectVolume 6000.0#
4735             ExpectBound 0, -1, -10.0#
4736             ExpectBound 1, -1, -15.0#
4737             ExpectBound 2, -1, 0.0#
4738             ExpectBound 0, 1, 10.0#
4739             ExpectBound 1, 1, 15.0#
4740             ExpectBound 2, 1, 10.0#
        Case 1
4742             ExpectVolume 7200.0#
4743             ExpectBound 0, -1, -10.0#
4744             ExpectBound 1, -1, -15.0#
4745             ExpectBound 2, -1, 0.0#
4746             ExpectBound 0, 1, 10.0#
4747             ExpectBound 1, 1, 15.0#
4748             ExpectBound 2, 1, 12.0#
        Case 2
4750             ExpectVolume 62831.85#
4751             ExpectBound 0, -1, -30.0#
4752             ExpectBound 1, -1, -30.0#
4753             ExpectBound 2, -1, 0.0#
4754             ExpectBound 0, 1, 30.0#
4755             ExpectBound 1, 1, 30.0#
4756             ExpectBound 2, 1, 40.0#
        Case 3
4758             ExpectVolume 47123.89#
4759             ExpectBound 2, -1, 0.0#
4760             ExpectBound 2, 1, 40.0#
        Case 4
4762             ExpectVolume 5803.65#
4763             ExpectBound 0, -1, -10.0#
4764             ExpectBound 1, -1, -15.0#
4765             ExpectBound 2, -1, 0.0#
4766             ExpectBound 0, 1, 10.0#
4767             ExpectBound 1, 1, 15.0#
4768             ExpectBound 2, 1, 10.0#
        Case 5
4770             ExpectVolume 5671.7#
4771             ExpectBound 0, -1, -10.0#
4772             ExpectBound 1, -1, -15.0#
4773             ExpectBound 2, -1, 0.0#
4774             ExpectBound 0, 1, 10.0#
4775             ExpectBound 1, 1, 15.0#
4776             ExpectBound 2, 1, 10.0#
        Case 6
4778             ExpectVolume 5991.42#
4779             ExpectBound 0, -1, -10.0#
4780             ExpectBound 1, -1, -15.0#
4781             ExpectBound 2, -1, 0.0#
4782             ExpectBound 0, 1, 10.0#
4783             ExpectBound 1, 1, 15.0#
4784             ExpectBound 2, 1, 10.0#
        Case 7
4786             ExpectVolume 5980.69#
4787             ExpectBound 0, -1, -10.0#
4788             ExpectBound 1, -1, -15.0#
4789             ExpectBound 2, -1, 0.0#
4790             ExpectBound 0, 1, 10.0#
4791             ExpectBound 1, 1, 15.0#
4792             ExpectBound 2, 1, 10.0#
        Case 8
4794             ExpectVolume 5982.83#
4795             ExpectBound 0, -1, -10.0#
4796             ExpectBound 1, -1, -15.0#
4797             ExpectBound 2, -1, 0.0#
4798             ExpectBound 0, 1, 10.0#
4799             ExpectBound 1, 1, 15.0#
4800             ExpectBound 2, 1, 10.0#
        Case 9
4802             ExpectBound 0, -1, -10.0#
4803             ExpectBound 1, -1, -15.0#
4804             ExpectBound 2, -1, 0.0#
4805             ExpectBound 0, 1, 10.0#
4806             ExpectBound 1, 1, 15.0#
4807             ExpectBound 2, 1, 10.0#
        Case 10
4809             ExpectBound 0, -1, -10.0#
4810             ExpectBound 1, -1, -15.0#
4811             ExpectBound 2, -1, 0.0#
4812             ExpectBound 0, 1, 10.0#
4813             ExpectBound 1, 1, 15.0#
4814             ExpectBound 2, 1, 10.0#
        Case 11
4816             ExpectVolume 5990.0#
4817             ExpectBound 0, -1, -10.0#
4818             ExpectBound 1, -1, -15.0#
4819             ExpectBound 2, -1, 0.0#
4820             ExpectBound 0, 1, 10.0#
4821             ExpectBound 1, 1, 15.0#
4822             ExpectBound 2, 1, 10.0#
        Case 12
4824             ExpectVolume 5977.5#
4825             ExpectBound 0, -1, -10.0#
4826             ExpectBound 1, -1, -15.0#
4827             ExpectBound 2, -1, 0.0#
4828             ExpectBound 0, 1, 10.0#
4829             ExpectBound 1, 1, 15.0#
4830             ExpectBound 2, 1, 10.0#
        Case 13
4832             ExpectVolume 5980.0#
4833             ExpectBound 0, -1, -10.0#
4834             ExpectBound 1, -1, -15.0#
4835             ExpectBound 2, -1, 0.0#
4836             ExpectBound 0, 1, 10.0#
4837             ExpectBound 1, 1, 15.0#
4838             ExpectBound 2, 1, 10.0#
        Case 14
4840             ExpectVolume 5980.0#
4841             ExpectBound 0, -1, -10.0#
4842             ExpectBound 1, -1, -15.0#
4843             ExpectBound 2, -1, 0.0#
4844             ExpectBound 0, 1, 10.0#
4845             ExpectBound 1, 1, 15.0#
4846             ExpectBound 2, 1, 10.0#
        Case 15
4848             ExpectVolume 5976.91#
4849             ExpectBound 0, -1, -10.0#
4850             ExpectBound 1, -1, -15.0#
4851             ExpectBound 2, -1, 0.0#
4852             ExpectBound 0, 1, 10.0#
4853             ExpectBound 1, 1, 15.0#
4854             ExpectBound 2, 1, 10.0#
        Case 16
4856             ExpectVolume 5976.91#
4857             ExpectBound 0, -1, -10.0#
4858             ExpectBound 1, -1, -15.0#
4859             ExpectBound 2, -1, 0.0#
4860             ExpectBound 0, 1, 10.0#
4861             ExpectBound 1, 1, 15.0#
4862             ExpectBound 2, 1, 10.0#
        Case 17
4864             ExpectVolume 2098.5#
4865             ExpectBound 0, -1, -10.0#
4866             ExpectBound 1, -1, -15.0#
4867             ExpectBound 2, -1, 0.0#
4868             ExpectBound 0, 1, 10.0#
4869             ExpectBound 1, 1, 15.0#
4870             ExpectBound 2, 1, 10.0#
        Case 18
4872             ExpectVolume 2672.0#
4873             ExpectBound 0, -1, -10.0#
4874             ExpectBound 1, -1, -15.0#
4875             ExpectBound 2, -1, 0.0#
4876             ExpectBound 0, 1, 10.0#
4877             ExpectBound 1, 1, 15.0#
4878             ExpectBound 2, 1, 10.0#
        Case 19
4880             ExpectVolume 11623.01#
4881             ExpectBound 0, -1, 0.0#
4882             ExpectBound 1, -1, 0.0#
4883             ExpectBound 2, -1, 0.0#
4884             ExpectBound 0, 1, 60.0#
4885             ExpectBound 1, 1, 40.0#
4886             ExpectBound 2, 1, 5.0#
        Case 20
4888             ExpectVolume 11497.35#
4889             ExpectBound 0, -1, 0.0#
4890             ExpectBound 1, -1, 0.0#
4891             ExpectBound 2, -1, 0.0#
4892             ExpectBound 0, 1, 60.0#
4893             ExpectBound 1, 1, 40.0#
4894             ExpectBound 2, 1, 5.0#
        Case 21
4896             ExpectVolume 13288.94#
4897             ExpectBound 0, -1, -30.0#
4898             ExpectBound 1, -1, -30.0#
4899             ExpectBound 2, -1, 0.0#
4900             ExpectBound 0, 1, 30.0#
4901             ExpectBound 1, 1, 30.0#
4902             ExpectBound 2, 1, 5.0#
        Case 22
4904             ExpectVolume 13006.19#
4905             ExpectBound 0, -1, -30.0#
4906             ExpectBound 1, -1, -30.0#
4907             ExpectBound 2, -1, 0.0#
4908             ExpectBound 0, 1, 30.0#
4909             ExpectBound 1, 1, 30.0#
4910             ExpectBound 2, 1, 5.0#
        Case 23
4912             ExpectVolume 6250.0#
4913             ExpectBound 0, -1, -10.0#
4914             ExpectBound 1, -1, -20.0#
4915             ExpectBound 2, -1, 0.0#
4916             ExpectBound 0, 1, 10.0#
4917             ExpectBound 1, 1, 20.0#
4918             ExpectBound 2, 1, 10.0#
        Case 24
4920             ExpectVolume 6300.0#
4921             ExpectBound 0, -1, -10.0#
4922             ExpectBound 1, -1, -20.0#
4923             ExpectBound 2, -1, 0.0#
4924             ExpectBound 0, 1, 10.0#
4925             ExpectBound 1, 1, 20.0#
4926             ExpectBound 2, 1, 10.0#
        Case 25
4928             ExpectVolume 825.71#
        Case 26
4930             ExpectVolume 1290.17#
        Case 27
4932             ExpectBound 0, -1, -10.0#
4933             ExpectBound 1, -1, -10.0#
4934             ExpectBound 2, -1, 0.0#
4935             ExpectBound 0, 1, 10.0#
4936             ExpectBound 1, 1, 10.0#
4937             ExpectBound 2, 1, 30.0#
        Case 28
4939             ExpectBound 0, -1, -10.0#
4940             ExpectBound 1, -1, -10.0#
4941             ExpectBound 2, -1, 0.0#
4942             ExpectBound 0, 1, 10.0#
4943             ExpectBound 1, 1, 10.0#
4944             ExpectBound 2, 1, 40.0#
        Case 29
4946             ExpectVolume 6000.0#
4947             ExpectSize 0, 20.0#
4948             ExpectSize 1, 30.0#
4949             ExpectSize 2, 10.0#
        Case 30
4951             ExpectVolume 9375.0#
4952             ExpectSize 0, 25.0#
4953             ExpectSize 1, 30.0#
4954             ExpectSize 2, 12.5#
        Case 31
4956             ExpectVolume 392.7#
4957             ExpectBound 0, -1, -5.0#
4958             ExpectBound 1, -1, -5.0#
4959             ExpectBound 2, -1, 15.0#
4960             ExpectBound 0, 1, 5.0#
4961             ExpectBound 1, 1, 5.0#
4962             ExpectBound 2, 1, 20.0#
        Case 32
4964             ExpectVolume 392.7#
4965             ExpectBound 0, -1, -5.0#
4966             ExpectBound 1, -1, -5.0#
4967             ExpectBound 2, -1, 20.0#
4968             ExpectBound 0, 1, 5.0#
4969             ExpectBound 1, 1, 5.0#
4970             ExpectBound 2, 1, 25.0#
        Case 33
4972             ExpectVolume 299.43#
        Case 34
4974             ExpectVolume 318.09#
        Case 35
4976             ExpectVolume 6000.0#
4977             ExpectBound 0, -1, -10.0#
4978             ExpectBound 1, -1, -15.0#
4979             ExpectBound 2, -1, 0.0#
4980             ExpectBound 0, 1, 10.0#
4981             ExpectBound 1, 1, 15.0#
4982             ExpectBound 2, 1, 10.0#
        Case 36
4984             ExpectVolume 6000.0#
4985             ExpectBound 0, -1, -10.0#
4986             ExpectBound 1, -1, -15.0#
4987             ExpectBound 2, -1, 0.0#
4988             ExpectBound 0, 1, 10.0#
4989             ExpectBound 1, 1, 15.0#
4990             ExpectBound 2, 1, 10.0#
        Case 37
4992             ExpectVolume 392.7#
4993             ExpectSize 0, 5.0#
4994             ExpectSize 1, 5.0#
4995             ExpectSize 2, 20.0#
        Case 38
4997             ExpectVolume 12000.0#
4998             ExpectBound 0, -1, 0.0#
4999             ExpectBound 1, -1, 0.0#
5000             ExpectBound 2, -1, 0.0#
5001             ExpectBound 0, 1, 100.0#
5002             ExpectBound 1, 1, 60.0#
5003             ExpectBound 2, 1, 2.0#
5004             ExpectSheet "bend_radius", 1.0#
5005             ExpectSheet "k_factor", 0.44#
5006             ExpectSheet "thickness", 2.0#
        Case 39
5008             ExpectVolume 15000.0#
5009             ExpectBound 0, -1, 0.0#
5010             ExpectBound 1, -1, 0.0#
5011             ExpectBound 2, -1, 0.0#
5012             ExpectBound 0, 1, 100.0#
5013             ExpectBound 1, 1, 60.0#
5014             ExpectBound 2, 1, 2.5#
5015             ExpectSheet "bend_radius", 1.0#
5016             ExpectSheet "k_factor", 0.44#
5017             ExpectSheet "thickness", 2.5#
        Case 40
5019             ExpectVolume 15428.32#
5020             ExpectBound 0, -1, 0.0#
5021             ExpectBound 1, -1, 0.0#
5022             ExpectBound 2, -1, 0.0#
5023             ExpectBound 0, 1, 100.0#
5024             ExpectBound 2, 1, 20.0#
5025             ExpectSheet "bend_radius", 1.0#
5026             ExpectSheet "k_factor", 0.44#
5027             ExpectSheet "thickness", 2.0#
        Case 41
5029             ExpectVolume 16428.32#
5030             ExpectBound 0, -1, 0.0#
5031             ExpectBound 1, -1, 0.0#
5032             ExpectBound 2, -1, 0.0#
5033             ExpectBound 0, 1, 100.0#
5034             ExpectBound 2, 1, 25.0#
5035             ExpectSheet "bend_radius", 1.0#
5036             ExpectSheet "k_factor", 0.44#
5037             ExpectSheet "thickness", 2.0#
        Case 42
5039             ExpectSheet "bend_radius", 1.0#
5040             ExpectSheet "k_factor", 0.44#
5041             ExpectSheet "thickness", 2.0#
        Case 43
5043             ExpectSheet "bend_radius", 1.0#
5044             ExpectSheet "k_factor", 0.44#
5045             ExpectSheet "thickness", 2.0#
        Case 44
5047             ExpectSheet "bend_radius", 1.0#
5048             ExpectSheet "k_factor", 0.44#
5049             ExpectSheet "thickness", 2.0#
        Case 45
5051             ExpectBound 0, -1, 0.0#
5052             ExpectBound 1, -1, 0.0#
5053             ExpectBound 2, -1, 0.0#
5054             ExpectBound 0, 1, 100.0#
5055             ExpectBound 2, 1, 20.0#
5056             ExpectSheet "bend_radius", 1.0#
5057             ExpectSheet "k_factor", 0.44#
5058             ExpectSheet "thickness", 2.0#
        Case 46
5060             ExpectBound 0, -1, 0.0#
5061             ExpectBound 1, -1, 0.0#
5062             ExpectBound 2, -1, 0.0#
5063             ExpectBound 0, 1, 100.0#
5064             ExpectBound 2, 1, 20.0#
5065             ExpectSheet "bend_radius", 1.0#
5066             ExpectSheet "k_factor", 0.44#
5067             ExpectSheet "thickness", 2.0#
        Case 47
5069             ExpectVolume 15428.32#
5070             ExpectBound 0, -1, 0.0#
5071             ExpectBound 1, -1, 0.0#
5072             ExpectBound 2, -1, 0.0#
5073             ExpectBound 0, 1, 100.0#
5074             ExpectBound 2, 1, 20.0#
5075             ExpectSheet "bend_radius", 1.0#
5076             ExpectSheet "k_factor", 0.44#
5077             ExpectSheet "thickness", 2.0#
        Case 49
5079             ExpectBound 0, -1, 0.0#
5080             ExpectBound 1, -1, 0.0#
5081             ExpectBound 2, -1, 0.0#
5082             ExpectBound 2, 1, 20.0#
5083             ExpectSheet "bend_radius", 1.0#
5084             ExpectSheet "k_factor", 0.44#
5085             ExpectSheet "thickness", 2.0#
        Case 50
5087             ExpectBound 0, -1, 0.0#
5088             ExpectBound 1, -1, 0.0#
5089             ExpectBound 2, -1, 0.0#
5090             ExpectBound 2, 1, 20.0#
5091             ExpectSheet "bend_radius", 1.0#
5092             ExpectSheet "k_factor", 0.44#
5093             ExpectSheet "thickness", 2.0#
        Case 51
5095             ExpectBound 0, -1, 0.0#
5096             ExpectBound 1, -1, 0.0#
5097             ExpectBound 2, -1, 0.0#
5098             ExpectBound 2, 1, 20.0#
5099             ExpectSheet "bend_radius", 1.0#
5100             ExpectSheet "k_factor", 0.44#
5101             ExpectSheet "thickness", 2.0#
        Case 52
5103             ExpectBound 0, -1, 0.0#
5104             ExpectBound 1, -1, 0.0#
5105             ExpectBound 2, -1, 0.0#
5106             ExpectBound 2, 1, 20.0#
5107             ExpectSheet "bend_radius", 1.0#
5108             ExpectSheet "k_factor", 0.44#
5109             ExpectSheet "thickness", 2.0#
        Case 53
5111             ExpectBound 0, -1, 0.0#
5112             ExpectBound 1, -1, 0.0#
5113             ExpectBound 2, -1, 0.0#
5114             ExpectBound 2, 1, 20.0#
5115             ExpectSheet "bend_radius", 1.0#
5116             ExpectSheet "k_factor", 0.44#
5117             ExpectSheet "thickness", 2.0#
        Case 54
5119             ExpectBound 0, -1, 0.0#
5120             ExpectBound 1, -1, 0.0#
5121             ExpectBound 2, -1, 0.0#
5122             ExpectBound 2, 1, 20.0#
5123             ExpectSheet "bend_radius", 1.0#
5124             ExpectSheet "k_factor", 0.44#
5125             ExpectSheet "thickness", 2.0#
        Case 55
5127             ExpectVolume 16970.8#
5128             ExpectSheet "bend_radius", 1.0#
5129             ExpectSheet "k_factor", 0.44#
5130             ExpectSheet "thickness", 2.0#
        Case 56
5132             ExpectVolume 17027.88#
5133             ExpectSheet "bend_radius", 1.0#
5134             ExpectSheet "k_factor", 0.44#
5135             ExpectSheet "thickness", 2.0#
        Case 60
5137             ExpectVolume 16970.8#
5138             ExpectSheet "bend_radius", 1.0#
5139             ExpectSheet "k_factor", 0.44#
5140             ExpectSheet "thickness", 2.0#
        Case 61
5142             ExpectSheet "bend_radius", 1.0#
5143             ExpectSheet "k_factor", 0.44#
5144             ExpectSheet "thickness", 2.0#
        Case 62
5146             ExpectBound 0, -1, 0.0#
5147             ExpectBound 1, -1, 0.0#
5148             ExpectBound 2, -1, 0.0#
5149             ExpectBound 2, 1, 20.0#
5150             ExpectSheet "bend_radius", 1.0#
5151             ExpectSheet "k_factor", 0.44#
5152             ExpectSheet "thickness", 2.0#
        Case 63
5154             ExpectVolume 15428.32#
5155             ExpectSheet "bend_radius", 1.0#
5156             ExpectSheet "k_factor", 0.44#
5157             ExpectSheet "thickness", 2.0#
        Case 64
5159             ExpectVolume 15428.32#
5160             ExpectSheet "bend_radius", 1.0#
5161             ExpectSheet "k_factor", 0.44#
5162             ExpectSheet "thickness", 2.0#
        Case 65
5164             ExpectVolume 15428.32#
5165             ExpectSheet "bend_radius", 1.0#
5166             ExpectSheet "k_factor", 0.44#
5167             ExpectSheet "thickness", 2.0#
        Case 66
5169             ExpectVolume 15428.32#
5170             ExpectSheet "bend_radius", 1.0#
5171             ExpectSheet "k_factor", 0.44#
5172             ExpectSheet "thickness", 2.0#
        Case 67
5174             ExpectVolume 11996.14#
5175             ExpectBound 0, -1, 0.0#
5176             ExpectBound 1, -1, 0.0#
5177             ExpectBound 2, -1, 0.0#
5178             ExpectBound 0, 1, 100.0#
5179             ExpectBound 1, 1, 60.0#
5180             ExpectBound 2, 1, 2.0#
5181             ExpectSheet "bend_radius", 1.0#
5182             ExpectSheet "k_factor", 0.44#
5183             ExpectSheet "thickness", 2.0#
        Case 68
5185             ExpectVolume 11989.27#
5186             ExpectBound 0, -1, 0.0#
5187             ExpectBound 1, -1, 0.0#
5188             ExpectBound 2, -1, 0.0#
5189             ExpectBound 0, 1, 100.0#
5190             ExpectBound 1, 1, 60.0#
5191             ExpectBound 2, 1, 2.0#
5192             ExpectSheet "bend_radius", 1.0#
5193             ExpectSheet "k_factor", 0.44#
5194             ExpectSheet "thickness", 2.0#
        Case 69
5196             ExpectVolume 11984.55#
5197             ExpectBound 0, -1, 0.0#
5198             ExpectBound 1, -1, 0.0#
5199             ExpectBound 2, -1, 0.0#
5200             ExpectBound 0, 1, 100.0#
5201             ExpectBound 1, 1, 60.0#
5202             ExpectBound 2, 1, 2.0#
5203             ExpectSheet "bend_radius", 1.0#
5204             ExpectSheet "k_factor", 0.44#
5205             ExpectSheet "thickness", 2.0#
        Case 70
5207             ExpectVolume 11943.45#
5208             ExpectBound 0, -1, 0.0#
5209             ExpectBound 1, -1, 0.0#
5210             ExpectBound 2, -1, 0.0#
5211             ExpectBound 0, 1, 100.0#
5212             ExpectBound 1, 1, 60.0#
5213             ExpectBound 2, 1, 2.0#
5214             ExpectSheet "bend_radius", 1.0#
5215             ExpectSheet "k_factor", 0.44#
5216             ExpectSheet "thickness", 2.0#
        Case 71
5218             ExpectVolume 11830.35#
5219             ExpectBound 0, -1, 0.0#
5220             ExpectBound 1, -1, 0.0#
5221             ExpectBound 2, -1, 0.0#
5222             ExpectBound 0, 1, 100.0#
5223             ExpectBound 1, 1, 60.0#
5224             ExpectBound 2, 1, 2.0#
5225             ExpectSheet "bend_radius", 1.0#
5226             ExpectSheet "k_factor", 0.44#
5227             ExpectSheet "thickness", 2.0#
        Case 72
5229             ExpectVolume 11660.71#
5230             ExpectBound 0, -1, 0.0#
5231             ExpectBound 1, -1, 0.0#
5232             ExpectBound 2, -1, 0.0#
5233             ExpectBound 0, 1, 100.0#
5234             ExpectBound 1, 1, 60.0#
5235             ExpectBound 2, 1, 2.0#
5236             ExpectSheet "bend_radius", 1.0#
5237             ExpectSheet "k_factor", 0.44#
5238             ExpectSheet "thickness", 2.0#
        Case 73
5240             ExpectVolume 11660.71#
5241             ExpectBound 0, -1, 0.0#
5242             ExpectBound 1, -1, 0.0#
5243             ExpectBound 2, -1, 0.0#
5244             ExpectBound 0, 1, 100.0#
5245             ExpectBound 1, 1, 60.0#
5246             ExpectBound 2, 1, 2.0#
5247             ExpectSheet "bend_radius", 1.0#
5248             ExpectSheet "k_factor", 0.44#
5249             ExpectSheet "thickness", 2.0#
        Case 97
5251             ExpectVolume 792.06#
5252             ExpectBound 0, -1, -11.0#
5253             ExpectBound 1, -1, -0.997#
5254             ExpectBound 2, -1, -11.0#
5255             ExpectBound 0, 1, 11.0#
5256             ExpectBound 1, 1, 20.997#
5257             ExpectBound 2, 1, 11.0#
        Case 98
5259             ExpectVolume 792.06#
5260             ExpectBound 0, -1, -11.0#
5261             ExpectBound 1, -1, -20.997#
5262             ExpectBound 2, -1, -11.0#
5263             ExpectBound 0, 1, 11.0#
5264             ExpectBound 1, 1, 0.997#
5265             ExpectBound 2, 1, 11.0#
        Case 99
5267             ExpectVolume 792.06#
5268             ExpectBound 0, -1, -11.0#
5269             ExpectBound 1, -1, -0.997#
5270             ExpectBound 2, -1, -11.0#
5271             ExpectBound 0, 1, 11.0#
5272             ExpectBound 1, 1, 20.997#
5273             ExpectBound 2, 1, 11.0#
        Case 100
5275             ExpectVolume 792.06#
5276             ExpectBound 0, -1, -11.0#
5277             ExpectBound 1, -1, -0.997#
5278             ExpectBound 2, -1, -11.0#
5279             ExpectBound 0, 1, 11.0#
5280             ExpectBound 1, 1, 20.997#
5281             ExpectBound 2, 1, 11.0#
        Case 101
5283             ExpectVolume 792.06#
5284             ExpectBound 0, -1, -11.0#
5285             ExpectBound 1, -1, -0.997#
5286             ExpectBound 2, -1, -11.0#
5287             ExpectBound 0, 1, 11.0#
5288             ExpectBound 1, 1, 20.997#
5289             ExpectBound 2, 1, 11.0#
        Case 102
5291             ExpectVolume 1580.51#
5292             ExpectBound 1, -1, -1.0#
5293             ExpectBound 1, 1, 1.0#
5294             ExpectSize 0, 59.512#
5295             ExpectSize 1, 2.0#
5296             ExpectSize 2, 57.023#
        Case 103
5298             ExpectBound 1, -1, -0.997#
5299             ExpectBound 1, 1, 20.998#
5300             ExpectSize 0, 28.612#
5301             ExpectSize 1, 21.995#
5302             ExpectSize 2, 28.173#
        Case 104
5304             ExpectBound 0, -1, -11.0#
5305             ExpectBound 1, -1, -0.997#
5306             ExpectBound 2, -1, -11.0#
5307             ExpectBound 0, 1, 11.0#
5308             ExpectBound 2, 1, 11.0#
        Case 105
5310             ExpectVolume 9608.63#
5311             ExpectBound 0, -1, 0.0#
5312             ExpectBound 1, -1, 0.0#
5313             ExpectBound 2, -1, 0.0#
5314             ExpectBound 0, 1, 40.0#
5315             ExpectBound 1, 1, 30.0#
5316             ExpectBound 2, 1, 30.0#
    End Select
5318     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5322     Select Case index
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
        Case 104: CandidateCount = 2
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
5349     Select Case index
        Case 9
5351             If number = 1 Then CandidateName = "legacy-routes"
5352             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5353             If number = 3 Then CandidateName = "featurefillet-newer-api"
5354             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 10
5356             If number = 1 Then CandidateName = "legacy-routes"
5357             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5358             If number = 3 Then CandidateName = "featurefillet-newer-api"
5359             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 49
5361             If number = 1 Then CandidateName = "length-less-thickness"
5362             If number = 2 Then CandidateName = "profile-less-thickness"
5363             If number = 3 Then CandidateName = "offset-less-thickness"
5364             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5366             If number = 1 Then CandidateName = "length-less-thickness"
5367             If number = 2 Then CandidateName = "profile-less-thickness"
5368             If number = 3 Then CandidateName = "offset-less-thickness"
5369             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5371             If number = 1 Then CandidateName = "length-less-thickness"
5372             If number = 2 Then CandidateName = "profile-less-thickness"
5373             If number = 3 Then CandidateName = "offset-less-thickness"
5374             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5376             If number = 1 Then CandidateName = "length-less-thickness"
5377             If number = 2 Then CandidateName = "profile-less-thickness"
5378             If number = 3 Then CandidateName = "offset-less-thickness"
5379             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5381             If number = 1 Then CandidateName = "length-less-thickness"
5382             If number = 2 Then CandidateName = "profile-less-thickness"
5383             If number = 3 Then CandidateName = "offset-less-thickness"
5384             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5386             If number = 1 Then CandidateName = "length-less-thickness"
5387             If number = 2 Then CandidateName = "profile-less-thickness"
5388             If number = 3 Then CandidateName = "offset-less-thickness"
5389             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5391             If number = 1 Then CandidateName = "reverse-false"
5392             If number = 2 Then CandidateName = "reverse-true"
5393             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5394             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5396             If number = 1 Then CandidateName = "reverse-false"
5397             If number = 2 Then CandidateName = "reverse-true"
5398             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5399             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5401             If number = 1 Then CandidateName = "reverse-false"
5402             If number = 2 Then CandidateName = "reverse-true"
5403             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5404             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5406             If number = 1 Then CandidateName = "reverse-false"
5407             If number = 2 Then CandidateName = "reverse-true"
5408             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5409             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5411             If number = 1 Then CandidateName = "length-less-thickness"
5412             If number = 2 Then CandidateName = "profile-less-thickness"
5413             If number = 3 Then CandidateName = "offset-less-thickness"
5414             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5416             If number = 1 Then CandidateName = "edge-distance-align1"
5417             If number = 2 Then CandidateName = "edge-distance-align2"
5418             If number = 3 Then CandidateName = "face-distance-align1"
5419             If number = 4 Then CandidateName = "face-distance-align2"
5420             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5422             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5423             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5424             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5425             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5426             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5427             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5428             If number = 7 Then CandidateName = "edge-start-vertex"
5429             If number = 8 Then CandidateName = "curve-start-vertex"
5430             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 98
5432             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5433             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5434             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5435             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5436             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5437             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5438             If number = 7 Then CandidateName = "edge-start-vertex"
5439             If number = 8 Then CandidateName = "curve-start-vertex"
5440             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5442             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5443             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5444             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5445             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5446             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5447             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5448             If number = 7 Then CandidateName = "edge-start-vertex"
5449             If number = 8 Then CandidateName = "curve-start-vertex"
5450             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5452             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5453             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5454             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5455             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5456             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5457             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5458             If number = 7 Then CandidateName = "edge-start-vertex"
5459             If number = 8 Then CandidateName = "curve-start-vertex"
5460             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5462             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5463             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5464             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5465             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5466             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5467             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5468             If number = 7 Then CandidateName = "edge-start-vertex"
5469             If number = 8 Then CandidateName = "curve-start-vertex"
5470             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5472             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5473             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5474             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5475             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5476             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5477             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5478             If number = 7 Then CandidateName = "edge-start-vertex"
5479             If number = 8 Then CandidateName = "curve-start-vertex"
5480             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5482             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5483             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5484             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5485             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5486             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5487             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5488             If number = 7 Then CandidateName = "edge-start-vertex"
5489             If number = 8 Then CandidateName = "curve-start-vertex"
5490             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5492             If number = 1 Then CandidateName = "height-pitch-cumulative-height"
5493             If number = 2 Then CandidateName = "revolution-pitch-revolutions"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5498     Select Case index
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
5610     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5614     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5620     Select Case index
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
5696             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5697             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5699             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5700             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5702             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5703             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5705             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5706             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5708             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5709             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5711             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5712             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5714             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5715             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5717             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5718             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5720             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5721             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5723             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5724             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5726             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5727             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5729             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5730             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5732             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5733             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5735             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5736             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5738             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5739             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5741             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5742             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5744             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5745             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5747             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5748             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5750             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5751             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5753             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5754             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5756             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5757             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5759             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5760             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5762             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5763             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5774             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5779     Select Case index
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
5812     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5815     doc.ClearSelection2 True
5816     StartSketch "XY", Nothing, 0.0#
5817     p = LocalPoint(0.0#, 0.0#, 0.0#)
5818     q = p
5819     p(0) = p(0) - 0.01#
5820     p(1) = p(1) - 0.015#
5821     q(0) = q(0) + 0.01#
5822     q(1) = q(1) + 0.015#
5823     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5824     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5826     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5827     EndEntity
5828     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5829     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5830     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5832     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5834     doc.SketchManager.InsertSketch True
5835     Set feature = NewestFeature()
5836     Remember "0", feature
5837     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5840     doc.ClearSelection2 True
5841     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5843     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5845     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5846     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5854     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5857     doc.ClearSelection2 True
5858     StartSketch "XY", Nothing, 0.0#
5859     p = LocalPoint(0.0#, 0.0#, 0.0#)
5860     q = p
5861     p(0) = p(0) - 0.01#
5862     p(1) = p(1) - 0.015#
5863     q(0) = q(0) + 0.01#
5864     q(1) = q(1) + 0.015#
5865     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5866     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5868     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5869     EndEntity
5870     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5871     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5872     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5874     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5876     doc.SketchManager.InsertSketch True
5877     Set feature = NewestFeature()
5878     Remember "0", feature
5879     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5882     doc.ClearSelection2 True
5883     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5885     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5887     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5888     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5897     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5900     doc.ClearSelection2 True
5901     StartSketch "XZ", Nothing, 0.0#
5902     p = LocalPoint(0.02#, 0.0#, 0.0#)
5903     q = LocalPoint(0.03#, 0.0#, 0.04#)
5904     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5905     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5907     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5908     EndEntity
5909     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5910     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5911     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5913     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5915     doc.SketchManager.InsertSketch True
5916     Set feature = NewestFeature()
5917     Remember "0", feature
5918     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5921     doc.ClearSelection2 True
5922     Set feature = Ref("last")
5923     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5925     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5927     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5929     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5931     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5932     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5941     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5944     doc.ClearSelection2 True
5945     StartSketch "XZ", Nothing, 0.0#
5946     p = LocalPoint(0.02#, 0.0#, 0.0#)
5947     q = LocalPoint(0.03#, 0.0#, 0.04#)
5948     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5949     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5951     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5952     EndEntity
5953     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5954     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5955     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5959     doc.SketchManager.InsertSketch True
5960     Set feature = NewestFeature()
5961     Remember "0", feature
5962     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5965     doc.ClearSelection2 True
5966     Set feature = Ref("last")
5967     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5971     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5973     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5975     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5976     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5985     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5988     doc.ClearSelection2 True
5989     StartSketch "XY", Nothing, 0.0#
5990     p = LocalPoint(0.0#, 0.0#, 0.0#)
5991     q = p
5992     p(0) = p(0) - 0.01#
5993     p(1) = p(1) - 0.015#
5994     q(0) = q(0) + 0.01#
5995     q(1) = q(1) + 0.015#
5996     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5997     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5999     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6000     EndEntity
6001     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6002     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6003     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6007     doc.SketchManager.InsertSketch True
6008     Set feature = NewestFeature()
6009     Remember "0", feature
6010     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6013     doc.ClearSelection2 True
6014     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6016     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6018     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6019     Remember "1", feature
6020     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6023     doc.ClearSelection2 True
6024     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6025     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6027     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6028     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6037     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6040     doc.ClearSelection2 True
6041     StartSketch "XY", Nothing, 0.0#
6042     p = LocalPoint(0.0#, 0.0#, 0.0#)
6043     q = p
6044     p(0) = p(0) - 0.01#
6045     p(1) = p(1) - 0.015#
6046     q(0) = q(0) + 0.01#
6047     q(1) = q(1) + 0.015#
6048     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6049     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6051     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6052     EndEntity
6053     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6054     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6055     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6057     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6059     doc.SketchManager.InsertSketch True
6060     Set feature = NewestFeature()
6061     Remember "0", feature
6062     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6065     doc.ClearSelection2 True
6066     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6068     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6070     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6071     Remember "1", feature
6072     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6075     doc.ClearSelection2 True
6076     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6077     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6079     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6080     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6088     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6091     doc.ClearSelection2 True
6092     StartSketch "XY", Nothing, 0.0#
6093     p = LocalPoint(0.0#, 0.0#, 0.0#)
6094     q = p
6095     p(0) = p(0) - 0.01#
6096     p(1) = p(1) - 0.015#
6097     q(0) = q(0) + 0.01#
6098     q(1) = q(1) + 0.015#
6099     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6100     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6102     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6103     EndEntity
6104     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6105     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6106     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6110     doc.SketchManager.InsertSketch True
6111     Set feature = NewestFeature()
6112     Remember "0", feature
6113     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6116     doc.ClearSelection2 True
6117     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6119     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6121     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6122     Remember "1", feature
6123     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6126     doc.ClearSelection2 True
6127     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6129     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6130     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6131     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6139     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6142     doc.ClearSelection2 True
6143     StartSketch "XY", Nothing, 0.0#
6144     p = LocalPoint(0.0#, 0.0#, 0.0#)
6145     q = p
6146     p(0) = p(0) - 0.01#
6147     p(1) = p(1) - 0.015#
6148     q(0) = q(0) + 0.01#
6149     q(1) = q(1) + 0.015#
6150     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6151     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6153     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6154     EndEntity
6155     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6156     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6157     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6161     doc.SketchManager.InsertSketch True
6162     Set feature = NewestFeature()
6163     Remember "0", feature
6164     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6167     doc.ClearSelection2 True
6168     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6170     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6172     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6173     Remember "1", feature
6174     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6177     doc.ClearSelection2 True
6178     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6180     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6181     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6182     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6190     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6193     doc.ClearSelection2 True
6194     StartSketch "XY", Nothing, 0.0#
6195     p = LocalPoint(0.0#, 0.0#, 0.0#)
6196     q = p
6197     p(0) = p(0) - 0.01#
6198     p(1) = p(1) - 0.015#
6199     q(0) = q(0) + 0.01#
6200     q(1) = q(1) + 0.015#
6201     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6202     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6204     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6205     EndEntity
6206     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6207     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6208     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6210     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6212     doc.SketchManager.InsertSketch True
6213     Set feature = NewestFeature()
6214     Remember "0", feature
6215     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6218     doc.ClearSelection2 True
6219     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6221     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6223     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6224     Remember "1", feature
6225     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6228     doc.ClearSelection2 True
6229     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6230     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6232     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6233     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6234     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6244     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6247     doc.ClearSelection2 True
6248     StartSketch "XY", Nothing, 0.0#
6249     p = LocalPoint(0.0#, 0.0#, 0.0#)
6250     q = p
6251     p(0) = p(0) - 0.01#
6252     p(1) = p(1) - 0.015#
6253     q(0) = q(0) + 0.01#
6254     q(1) = q(1) + 0.015#
6255     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
6269     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6272     doc.ClearSelection2 True
6273     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6275     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6277     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6278     Remember "1", feature
6279     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6282     doc.ClearSelection2 True
6283     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6284     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6285     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6286         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6287         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6289         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6290         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6291         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6293         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6295     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6296     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6306     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6309     doc.ClearSelection2 True
6310     StartSketch "XY", Nothing, 0.0#
6311     p = LocalPoint(0.0#, 0.0#, 0.0#)
6312     q = p
6313     p(0) = p(0) - 0.01#
6314     p(1) = p(1) - 0.015#
6315     q(0) = q(0) + 0.01#
6316     q(1) = q(1) + 0.015#
6317     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6318     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6320     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6321     EndEntity
6322     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6323     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6324     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6326     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6328     doc.SketchManager.InsertSketch True
6329     Set feature = NewestFeature()
6330     Remember "0", feature
6331     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6334     doc.ClearSelection2 True
6335     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6337     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6339     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6340     Remember "1", feature
6341     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6344     doc.ClearSelection2 True
6345     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6346     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6347     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6348         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6349         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6351         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6352         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6353         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6355         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6357     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6358     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6366     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6369     doc.ClearSelection2 True
6370     StartSketch "XY", Nothing, 0.0#
6371     p = LocalPoint(0.0#, 0.0#, 0.0#)
6372     q = p
6373     p(0) = p(0) - 0.01#
6374     p(1) = p(1) - 0.015#
6375     q(0) = q(0) + 0.01#
6376     q(1) = q(1) + 0.015#
6377     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6378     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6380     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6381     EndEntity
6382     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6383     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6384     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6386     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6388     doc.SketchManager.InsertSketch True
6389     Set feature = NewestFeature()
6390     Remember "0", feature
6391     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6394     doc.ClearSelection2 True
6395     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6397     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6399     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6400     Remember "1", feature
6401     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6404     doc.ClearSelection2 True
6405     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6407     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6408     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6409     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6417     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6420     doc.ClearSelection2 True
6421     StartSketch "XY", Nothing, 0.0#
6422     p = LocalPoint(0.0#, 0.0#, 0.0#)
6423     q = p
6424     p(0) = p(0) - 0.01#
6425     p(1) = p(1) - 0.015#
6426     q(0) = q(0) + 0.01#
6427     q(1) = q(1) + 0.015#
6428     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6429     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6431     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6432     EndEntity
6433     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6434     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6435     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6437     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6439     doc.SketchManager.InsertSketch True
6440     Set feature = NewestFeature()
6441     Remember "0", feature
6442     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6445     doc.ClearSelection2 True
6446     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6448     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6450     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6451     Remember "1", feature
6452     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6455     doc.ClearSelection2 True
6456     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6458     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6459     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6460     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6468     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6471     doc.ClearSelection2 True
6472     StartSketch "XY", Nothing, 0.0#
6473     p = LocalPoint(0.0#, 0.0#, 0.0#)
6474     q = p
6475     p(0) = p(0) - 0.01#
6476     p(1) = p(1) - 0.015#
6477     q(0) = q(0) + 0.01#
6478     q(1) = q(1) + 0.015#
6479     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6480     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6482     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6483     EndEntity
6484     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6485     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6486     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6488     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6490     doc.SketchManager.InsertSketch True
6491     Set feature = NewestFeature()
6492     Remember "0", feature
6493     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6496     doc.ClearSelection2 True
6497     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6499     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6501     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6502     Remember "1", feature
6503     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6506     doc.ClearSelection2 True
6507     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6508     If swMajor >= 34 Then
6509         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6511         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6514         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6516     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6517     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6525     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6528     doc.ClearSelection2 True
6529     StartSketch "XY", Nothing, 0.0#
6530     p = LocalPoint(0.0#, 0.0#, 0.0#)
6531     q = p
6532     p(0) = p(0) - 0.01#
6533     p(1) = p(1) - 0.015#
6534     q(0) = q(0) + 0.01#
6535     q(1) = q(1) + 0.015#
6536     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6537     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6539     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6540     EndEntity
6541     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6542     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6543     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6545     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6547     doc.SketchManager.InsertSketch True
6548     Set feature = NewestFeature()
6549     Remember "0", feature
6550     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6553     doc.ClearSelection2 True
6554     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6556     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6558     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6559     Remember "1", feature
6560     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6563     doc.ClearSelection2 True
6564     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6565     If swMajor >= 34 Then
6566         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6568         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6571         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6573     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6574     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6582     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6585     doc.ClearSelection2 True
6586     StartSketch "XY", Nothing, 0.0#
6587     p = LocalPoint(0.0#, 0.0#, 0.0#)
6588     q = p
6589     p(0) = p(0) - 0.01#
6590     p(1) = p(1) - 0.015#
6591     q(0) = q(0) + 0.01#
6592     q(1) = q(1) + 0.015#
6593     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6594     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6596     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6597     EndEntity
6598     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6599     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6600     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6602     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6604     doc.SketchManager.InsertSketch True
6605     Set feature = NewestFeature()
6606     Remember "0", feature
6607     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6610     doc.ClearSelection2 True
6611     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6613     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6615     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6616     Remember "1", feature
6617     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6620     doc.ClearSelection2 True
6621     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6622     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6623     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6631     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
6635     StartSketch "XY", Nothing, 0.0#
6636     p = LocalPoint(0.0#, 0.0#, 0.0#)
6637     q = p
6638     p(0) = p(0) - 0.01#
6639     p(1) = p(1) - 0.015#
6640     q(0) = q(0) + 0.01#
6641     q(1) = q(1) + 0.015#
6642     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6643     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6645     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6646     EndEntity
6647     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6648     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6649     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6651     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6653     doc.SketchManager.InsertSketch True
6654     Set feature = NewestFeature()
6655     Remember "0", feature
6656     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6659     doc.ClearSelection2 True
6660     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6662     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6664     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6665     Remember "1", feature
6666     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6669     doc.ClearSelection2 True
6670     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6671     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6672     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6680     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6683     doc.ClearSelection2 True
6684     StartSketch "XY", Nothing, 0.0#
6685     p = LocalPoint(0.0#, 0.0#, 0.0#)
6686     q = p
6687     p(0) = p(0) - 0.01#
6688     p(1) = p(1) - 0.015#
6689     q(0) = q(0) + 0.01#
6690     q(1) = q(1) + 0.015#
6691     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6692     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6694     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6695     EndEntity
6696     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6697     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6698     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6700     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6702     doc.SketchManager.InsertSketch True
6703     Set feature = NewestFeature()
6704     Remember "0", feature
6705     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6708     doc.ClearSelection2 True
6709     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6711     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6713     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6714     Remember "1", feature
6715     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6718     doc.ClearSelection2 True
6719     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6721     doc.InsertFeatureShell 0.0015#, False
6722     Set feature = NewestFeature()
6723     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6725     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6726     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6734     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
6738     StartSketch "XY", Nothing, 0.0#
6739     p = LocalPoint(0.0#, 0.0#, 0.0#)
6740     q = p
6741     p(0) = p(0) - 0.01#
6742     p(1) = p(1) - 0.015#
6743     q(0) = q(0) + 0.01#
6744     q(1) = q(1) + 0.015#
6745     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6746     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6748     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6749     EndEntity
6750     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6751     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6752     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6754     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6756     doc.SketchManager.InsertSketch True
6757     Set feature = NewestFeature()
6758     Remember "0", feature
6759     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6762     doc.ClearSelection2 True
6763     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6765     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6767     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6768     Remember "1", feature
6769     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6772     doc.ClearSelection2 True
6773     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6775     doc.InsertFeatureShell 0.002#, False
6776     Set feature = NewestFeature()
6777     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6779     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6780     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6791     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6794     doc.ClearSelection2 True
6795     StartSketch "XY", Nothing, 0.0#
6796     p = LocalPoint(0.0#, 0.0#, 0.0#)
6797     q = LocalPoint(0.06#, 0.04#, 0.0#)
6798     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6799     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6801     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6802     EndEntity
6803     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6804     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6805     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6807     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6809     doc.SketchManager.InsertSketch True
6810     Set feature = NewestFeature()
6811     Remember "0", feature
6812     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6815     doc.ClearSelection2 True
6816     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6818     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6820     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6821     Remember "1", feature
6822     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6825     doc.ClearSelection2 True
6826     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6827     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6829     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6830     Remember "hole", feature
6831     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6834     doc.ClearSelection2 True
6835     Set axis1 = WorldAxis(1, 0, 0)
6836     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6838     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6840     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6842     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6843     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6845     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6847     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6848     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6859     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6862     doc.ClearSelection2 True
6863     StartSketch "XY", Nothing, 0.0#
6864     p = LocalPoint(0.0#, 0.0#, 0.0#)
6865     q = LocalPoint(0.06#, 0.04#, 0.0#)
6866     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6867     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6869     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6870     EndEntity
6871     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6872     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6873     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6875     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6877     doc.SketchManager.InsertSketch True
6878     Set feature = NewestFeature()
6879     Remember "0", feature
6880     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6883     doc.ClearSelection2 True
6884     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6886     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6888     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6889     Remember "1", feature
6890     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6893     doc.ClearSelection2 True
6894     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6895     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6897     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6898     Remember "hole", feature
6899     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6902     doc.ClearSelection2 True
6903     Set axis1 = WorldAxis(1, 0, 0)
6904     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6908     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6910     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6911     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6913     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6915     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6916     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6925     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6928     doc.ClearSelection2 True
6929     StartSketch "XY", Nothing, 0.0#
6930     p = LocalPoint(0.0#, 0.0#, 0.0#)
6931     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6932     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6934     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6935     EndEntity
6936     Require segment, "Sketch entity creation failed"
6937     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6939     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6941     doc.SketchManager.InsertSketch True
6942     Set feature = NewestFeature()
6943     Remember "0", feature
6944     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6947     doc.ClearSelection2 True
6948     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6950     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6952     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6953     Remember "1", feature
6954     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6957     doc.ClearSelection2 True
6958     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6959     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6961     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6962     Remember "hole", feature
6963     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6966     doc.ClearSelection2 True
6967     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6971     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6972     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6974     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6976     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6977     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6989     doc.ClearSelection2 True
6990     StartSketch "XY", Nothing, 0.0#
6991     p = LocalPoint(0.0#, 0.0#, 0.0#)
6992     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6993     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6995     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6996     EndEntity
6997     Require segment, "Sketch entity creation failed"
6998     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7000     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7002     doc.SketchManager.InsertSketch True
7003     Set feature = NewestFeature()
7004     Remember "0", feature
7005     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7008     doc.ClearSelection2 True
7009     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7011     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7013     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7014     Remember "1", feature
7015     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7018     doc.ClearSelection2 True
7019     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7020     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7022     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7023     Remember "hole", feature
7024     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7027     doc.ClearSelection2 True
7028     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7030     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7032     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7033     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7035     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7037     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7038     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7046     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7049     doc.ClearSelection2 True
7050     StartSketch "XY", Nothing, 0.0#
7051     p = LocalPoint(0.0#, 0.0#, 0.0#)
7052     q = p
7053     p(0) = p(0) - 0.01#
7054     p(1) = p(1) - 0.015#
7055     q(0) = q(0) + 0.01#
7056     q(1) = q(1) + 0.015#
7057     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
7071     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7074     doc.ClearSelection2 True
7075     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7077     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7079     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7080     Remember "1", feature
7081     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7084     doc.ClearSelection2 True
7085     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7086     p = LocalPoint(0.0#, 0.015#, 0.005#)
7087     q = p
7088     p(0) = p(0) - 0.0025#
7089     p(1) = p(1) - 0.0025#
7090     q(0) = q(0) + 0.0025#
7091     q(1) = q(1) + 0.0025#
7092     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7093     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7095     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7096     EndEntity
7097     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7098     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7099     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7101     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7103     doc.SketchManager.InsertSketch True
7104     Set feature = NewestFeature()
7105     Remember "boss_profile", feature
7106     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7109     doc.ClearSelection2 True
7110     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7112     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7114     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7115     Remember "boss", feature
7116     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7119     doc.ClearSelection2 True
7120     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7122     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7124     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7125     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7127     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7129     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7130     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7138     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7141     doc.ClearSelection2 True
7142     StartSketch "XY", Nothing, 0.0#
7143     p = LocalPoint(0.0#, 0.0#, 0.0#)
7144     q = p
7145     p(0) = p(0) - 0.01#
7146     p(1) = p(1) - 0.015#
7147     q(0) = q(0) + 0.01#
7148     q(1) = q(1) + 0.015#
7149     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7150     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7152     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7153     EndEntity
7154     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7155     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7156     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7158     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7160     doc.SketchManager.InsertSketch True
7161     Set feature = NewestFeature()
7162     Remember "0", feature
7163     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
7167     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7169     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7171     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7172     Remember "1", feature
7173     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7176     doc.ClearSelection2 True
7177     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7178     p = LocalPoint(0.0#, 0.015#, 0.005#)
7179     q = p
7180     p(0) = p(0) - 0.003#
7181     p(1) = p(1) - 0.0025#
7182     q(0) = q(0) + 0.003#
7183     q(1) = q(1) + 0.0025#
7184     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7185     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7187     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7188     EndEntity
7189     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7190     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7191     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7195     doc.SketchManager.InsertSketch True
7196     Set feature = NewestFeature()
7197     Remember "boss_profile", feature
7198     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7201     doc.ClearSelection2 True
7202     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7204     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7206     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7207     Remember "boss", feature
7208     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7211     doc.ClearSelection2 True
7212     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7214     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7216     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7217     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7219     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7221     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7222     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7231     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7234     doc.ClearSelection2 True
7235     StartSketch "XY", Nothing, 0.0#
7236     p = LocalPoint(0.0#, 0.0#, 0.0#)
7237     q = LocalPoint(0.03#, 0.0#, 0.0#)
7238     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7239     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7241     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7242     EndEntity
7243     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7245     segment.ConstructionGeometry = False
7246     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7247     p = LocalPoint(0.03#, 0.0#, 0.0#)
7248     q = LocalPoint(0.04#, 0.01#, 0.0#)
7249     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7250     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7251     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7253     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7254     EndEntity
7255     Require segment, "Sketch entity creation failed"
7256     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7257     p = LocalPoint(0.04#, 0.01#, 0.0#)
7258     q = LocalPoint(0.04#, 0.03#, 0.0#)
7259     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7260     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7262     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7263     EndEntity
7264     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7266     segment.ConstructionGeometry = False
7267     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7271     doc.SketchManager.InsertSketch True
7272     Set feature = NewestFeature()
7273     Remember "path", feature
7274     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7277     doc.ClearSelection2 True
7278     StartSketch "YZ", Nothing, 0.0#
7279     p = LocalPoint(0.0#, 0.0#, 0.0#)
7280     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7281     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7283     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7284     EndEntity
7285     Require segment, "Sketch entity creation failed"
7286     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7288     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7290     doc.SketchManager.InsertSketch True
7291     Set feature = NewestFeature()
7292     Remember "profile", feature
7293     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
7297     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7299     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7300     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7302     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7304     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7305     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7314     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7317     doc.ClearSelection2 True
7318     StartSketch "XY", Nothing, 0.0#
7319     p = LocalPoint(0.0#, 0.0#, 0.0#)
7320     q = LocalPoint(0.03#, 0.0#, 0.0#)
7321     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7322     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7324     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7325     EndEntity
7326     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7328     segment.ConstructionGeometry = False
7329     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7330     p = LocalPoint(0.03#, 0.0#, 0.0#)
7331     q = LocalPoint(0.04#, 0.01#, 0.0#)
7332     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7334     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7336     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7337     EndEntity
7338     Require segment, "Sketch entity creation failed"
7339     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7340     p = LocalPoint(0.04#, 0.01#, 0.0#)
7341     q = LocalPoint(0.04#, 0.03#, 0.0#)
7342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7343     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7345     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7346     EndEntity
7347     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7349     segment.ConstructionGeometry = False
7350     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7354     doc.SketchManager.InsertSketch True
7355     Set feature = NewestFeature()
7356     Remember "path", feature
7357     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7360     doc.ClearSelection2 True
7361     StartSketch "YZ", Nothing, 0.0#
7362     p = LocalPoint(0.0#, 0.0#, 0.0#)
7363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7364     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7366     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7367     EndEntity
7368     Require segment, "Sketch entity creation failed"
7369     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7373     doc.SketchManager.InsertSketch True
7374     Set feature = NewestFeature()
7375     Remember "profile", feature
7376     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7379     doc.ClearSelection2 True
7380     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7382     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7383     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7385     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7387     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7388     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7397     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7400     doc.ClearSelection2 True
7401     StartSketch "XY", Nothing, 0.0#
7402     p = LocalPoint(0.0#, 0.0#, 0.0#)
7403     q = p
7404     p(0) = p(0) - 0.01#
7405     p(1) = p(1) - 0.01#
7406     q(0) = q(0) + 0.01#
7407     q(1) = q(1) + 0.01#
7408     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7409     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7411     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7412     EndEntity
7413     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7414     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7415     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7417     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7419     doc.SketchManager.InsertSketch True
7420     Set feature = NewestFeature()
7421     Remember "bottom", feature
7422     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7425     doc.ClearSelection2 True
7426     StartSketch "XY", Nothing, 0.03#
7427     p = LocalPoint(0.0#, 0.0#, 0.03#)
7428     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7429     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7431     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7432     EndEntity
7433     Require segment, "Sketch entity creation failed"
7434     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7436     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7438     doc.SketchManager.InsertSketch True
7439     Set feature = NewestFeature()
7440     Remember "top", feature
7441     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7444     doc.ClearSelection2 True
7445     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7447     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7448     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7450     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7452     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7453     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7462     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7465     doc.ClearSelection2 True
7466     StartSketch "XY", Nothing, 0.0#
7467     p = LocalPoint(0.0#, 0.0#, 0.0#)
7468     q = p
7469     p(0) = p(0) - 0.01#
7470     p(1) = p(1) - 0.01#
7471     q(0) = q(0) + 0.01#
7472     q(1) = q(1) + 0.01#
7473     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7474     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7476     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7477     EndEntity
7478     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7479     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7480     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7482     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7484     doc.SketchManager.InsertSketch True
7485     Set feature = NewestFeature()
7486     Remember "bottom", feature
7487     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7490     doc.ClearSelection2 True
7491     StartSketch "XY", Nothing, 0.04#
7492     p = LocalPoint(0.0#, 0.0#, 0.04#)
7493     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7494     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7496     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7497     EndEntity
7498     Require segment, "Sketch entity creation failed"
7499     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7501     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7503     doc.SketchManager.InsertSketch True
7504     Set feature = NewestFeature()
7505     Remember "top", feature
7506     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7509     doc.ClearSelection2 True
7510     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7512     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7513     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7515     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7517     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7518     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7527     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7530     doc.ClearSelection2 True
7531     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7533     Set feature = doc.FirstFeature()
7534     Remember "0", feature
7535     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7538     doc.ClearSelection2 True
7539     StartSketch "XY", Nothing, 0.0#
7540     p = LocalPoint(0.0#, 0.0#, 0.0#)
7541     q = p
7542     p(0) = p(0) - 0.01#
7543     p(1) = p(1) - 0.015#
7544     q(0) = q(0) + 0.01#
7545     q(1) = q(1) + 0.015#
7546     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7547     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7549     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7550     EndEntity
7551     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7552     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7553     Set widthDimension = lastDimension
7554     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7556     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7558     doc.SketchManager.InsertSketch True
7559     Set feature = NewestFeature()
7560     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7561     Set widthDimension = Nothing
7562     Remember "1", feature
7563     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7566     doc.ClearSelection2 True
7567     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7569     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7571     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7572     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7574     Set display = feature.GetFirstDisplayDimension()
7575     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7577     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7578     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7587     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7590     doc.ClearSelection2 True
7591     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7593     Set feature = doc.FirstFeature()
7594     Remember "0", feature
7595     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7598     doc.ClearSelection2 True
7599     StartSketch "XY", Nothing, 0.0#
7600     p = LocalPoint(0.0#, 0.0#, 0.0#)
7601     q = p
7602     p(0) = p(0) - 0.0125#
7603     p(1) = p(1) - 0.015#
7604     q(0) = q(0) + 0.0125#
7605     q(1) = q(1) + 0.015#
7606     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7607     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7609     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7610     EndEntity
7611     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7612     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7613     Set widthDimension = lastDimension
7614     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7616     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7618     doc.SketchManager.InsertSketch True
7619     Set feature = NewestFeature()
7620     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7621     Set widthDimension = Nothing
7622     Remember "1", feature
7623     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7626     doc.ClearSelection2 True
7627     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7629     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7631     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7632     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7634     Set display = feature.GetFirstDisplayDimension()
7635     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7637     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7638     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7645     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7648     doc.ClearSelection2 True
7649     StartSketch "XY", Nothing, 0.015#
7650     p = LocalPoint(0.0#, 0.0#, 0.015#)
7651     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7652     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7654     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7655     EndEntity
7656     Require segment, "Sketch entity creation failed"
7657     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7661     doc.SketchManager.InsertSketch True
7662     Set feature = NewestFeature()
7663     Remember "0", feature
7664     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7667     doc.ClearSelection2 True
7668     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7670     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7672     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7673     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7680     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7683     doc.ClearSelection2 True
7684     StartSketch "XY", Nothing, 0.02#
7685     p = LocalPoint(0.0#, 0.0#, 0.02#)
7686     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7687     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7689     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7690     EndEntity
7691     Require segment, "Sketch entity creation failed"
7692     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7694     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7696     doc.SketchManager.InsertSketch True
7697     Set feature = NewestFeature()
7698     Remember "0", feature
7699     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7702     doc.ClearSelection2 True
7703     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7705     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7707     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7708     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7716     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7719     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7721     doc.SketchManager.Insert3DSketch True
7722     p = Array(0.0#, 0.0#, 0.0#)
7723     q = Array(0.02#, 0.0#, 0.0#)
7724     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7725     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7727     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7728     EndEntity
7729     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7731     segment.ConstructionGeometry = False
7732     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7733     p = Array(0.02#, 0.0#, 0.0#)
7734     q = Array(0.02#, 0.02#, 0.01#)
7735     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7736     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7738     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7739     EndEntity
7740     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7742     segment.ConstructionGeometry = False
7743     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7745     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7747     doc.SketchManager.Insert3DSketch True
7748     Set feature = NewestFeature()
7749     Remember "path", feature
7750     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7753     doc.ClearSelection2 True
7754     StartSketch "YZ", Nothing, 0.0#
7755     p = LocalPoint(0.0#, 0.0#, 0.0#)
7756     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7757     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7759     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7760     EndEntity
7761     Require segment, "Sketch entity creation failed"
7762     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7764     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7766     doc.SketchManager.InsertSketch True
7767     Set feature = NewestFeature()
7768     Remember "profile", feature
7769     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7772     doc.ClearSelection2 True
7773     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7775     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7776     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7778     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7780     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7781     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7789     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7792     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7794     doc.SketchManager.Insert3DSketch True
7795     p = Array(0.0#, 0.0#, 0.0#)
7796     q = Array(0.02#, 0.0#, 0.0#)
7797     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7798     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7800     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7801     EndEntity
7802     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7804     segment.ConstructionGeometry = False
7805     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7806     p = Array(0.02#, 0.0#, 0.0#)
7807     q = Array(0.02#, 0.02#, 0.015#)
7808     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7809     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7811     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7812     EndEntity
7813     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7815     segment.ConstructionGeometry = False
7816     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7818     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7820     doc.SketchManager.Insert3DSketch True
7821     Set feature = NewestFeature()
7822     Remember "path", feature
7823     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7826     doc.ClearSelection2 True
7827     StartSketch "YZ", Nothing, 0.0#
7828     p = LocalPoint(0.0#, 0.0#, 0.0#)
7829     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7830     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7832     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7833     EndEntity
7834     Require segment, "Sketch entity creation failed"
7835     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7837     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7839     doc.SketchManager.InsertSketch True
7840     Set feature = NewestFeature()
7841     Remember "profile", feature
7842     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7845     doc.ClearSelection2 True
7846     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7848     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7849     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7851     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7853     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7854     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7863     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7866     doc.ClearSelection2 True
7867     StartSketch "XY", Nothing, 0.0#
7868     p = LocalPoint(0.0#, 0.0#, 0.0#)
7869     q = p
7870     p(0) = p(0) - 0.01#
7871     p(1) = p(1) - 0.015#
7872     q(0) = q(0) + 0.01#
7873     q(1) = q(1) + 0.015#
7874     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7875     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7877     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7878     EndEntity
7879     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7880     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7881     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7883     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7885     doc.SketchManager.InsertSketch True
7886     Set feature = NewestFeature()
7887     Remember "0", feature
7888     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7891     doc.ClearSelection2 True
7892     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7894     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7896     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7897     Remember "1", feature
7898     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7901     doc.ClearSelection2 True
7902     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7904     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7906     doc.GraphicsRedraw2
7907     Set feature = lastFeature
7908     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7917     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7920     doc.ClearSelection2 True
7921     StartSketch "XY", Nothing, 0.0#
7922     p = LocalPoint(0.0#, 0.0#, 0.0#)
7923     q = p
7924     p(0) = p(0) - 0.01#
7925     p(1) = p(1) - 0.015#
7926     q(0) = q(0) + 0.01#
7927     q(1) = q(1) + 0.015#
7928     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7929     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7931     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7932     EndEntity
7933     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7934     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7935     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7937     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7939     doc.SketchManager.InsertSketch True
7940     Set feature = NewestFeature()
7941     Remember "0", feature
7942     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7945     doc.ClearSelection2 True
7946     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7948     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7950     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7951     Remember "1", feature
7952     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7955     doc.ClearSelection2 True
7956     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7958     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7960     doc.GraphicsRedraw2
7961     Set feature = lastFeature
7962     Remember "2", feature
7963     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7966     doc.ClearSelection2 True
7967     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7969     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7971     doc.GraphicsRedraw2
7972     Set feature = lastFeature
7973     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7980     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7983     doc.ClearSelection2 True
7984     StartSketch "XY", Nothing, 0.0#
7985     p = LocalPoint(0.0#, 0.0#, 0.0#)
7986     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7987     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7989     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7990     EndEntity
7991     Require segment, "Sketch entity creation failed"
7992     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7994     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7996     doc.SketchManager.InsertSketch True
7997     Set feature = NewestFeature()
7998     Remember "0", feature
7999     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8002     doc.ClearSelection2 True
8003     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8005     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8007     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8008     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8016     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8019     doc.ClearSelection2 True
8020     StartSketch "XY", Nothing, 0.0#
8021     p = LocalPoint(0.0#, 0.0#, 0.0#)
8022     q = LocalPoint(0.1#, 0.06#, 0.0#)
8023     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8024     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8026     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8027     EndEntity
8028     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8029     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8030     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8032     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8034     doc.SketchManager.InsertSketch True
8035     Set feature = NewestFeature()
8036     Remember "0", feature
8037     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8040     doc.ClearSelection2 True
8041     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8042     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8050     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8053     doc.ClearSelection2 True
8054     StartSketch "XY", Nothing, 0.0#
8055     p = LocalPoint(0.0#, 0.0#, 0.0#)
8056     q = LocalPoint(0.1#, 0.06#, 0.0#)
8057     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8058     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8060     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8061     EndEntity
8062     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8063     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8064     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8066     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8068     doc.SketchManager.InsertSketch True
8069     Set feature = NewestFeature()
8070     Remember "0", feature
8071     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8074     doc.ClearSelection2 True
8075     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8076     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8085     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8088     doc.ClearSelection2 True
8089     StartSketch "XY", Nothing, 0.0#
8090     p = LocalPoint(0.0#, 0.0#, 0.0#)
8091     q = LocalPoint(0.1#, 0.06#, 0.0#)
8092     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8093     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8095     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8096     EndEntity
8097     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8098     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8099     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8101     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8103     doc.SketchManager.InsertSketch True
8104     Set feature = NewestFeature()
8105     Remember "0", feature
8106     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8109     doc.ClearSelection2 True
8110     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8111     Remember "1", feature
8112     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8115     doc.ClearSelection2 True
8116     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8117     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8118     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8130     doc.ClearSelection2 True
8131     StartSketch "XY", Nothing, 0.0#
8132     p = LocalPoint(0.0#, 0.0#, 0.0#)
8133     q = LocalPoint(0.1#, 0.06#, 0.0#)
8134     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8135     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8137     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8138     EndEntity
8139     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8140     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8141     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8143     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8145     doc.SketchManager.InsertSketch True
8146     Set feature = NewestFeature()
8147     Remember "0", feature
8148     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8151     doc.ClearSelection2 True
8152     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8153     Remember "1", feature
8154     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8157     doc.ClearSelection2 True
8158     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8159     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8160     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8169     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8172     doc.ClearSelection2 True
8173     StartSketch "XY", Nothing, 0.0#
8174     p = LocalPoint(0.0#, 0.0#, 0.0#)
8175     q = LocalPoint(0.1#, 0.06#, 0.0#)
8176     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8177     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8179     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8180     EndEntity
8181     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8182     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8183     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8185     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8187     doc.SketchManager.InsertSketch True
8188     Set feature = NewestFeature()
8189     Remember "0", feature
8190     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8193     doc.ClearSelection2 True
8194     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8195     Remember "1", feature
8196     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8199     doc.ClearSelection2 True
8200     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8201     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8202     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8211     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8214     doc.ClearSelection2 True
8215     StartSketch "XY", Nothing, 0.0#
8216     p = LocalPoint(0.0#, 0.0#, 0.0#)
8217     q = LocalPoint(0.1#, 0.06#, 0.0#)
8218     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8219     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8221     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8222     EndEntity
8223     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8224     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8225     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8227     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8229     doc.SketchManager.InsertSketch True
8230     Set feature = NewestFeature()
8231     Remember "0", feature
8232     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8235     doc.ClearSelection2 True
8236     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8237     Remember "1", feature
8238     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8241     doc.ClearSelection2 True
8242     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8243     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8244     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
8280     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8283     doc.ClearSelection2 True
8284     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8285     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8286     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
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
8323     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8326     doc.ClearSelection2 True
8327     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8328     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8329     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8330     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8340     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8343     doc.ClearSelection2 True
8344     StartSketch "XY", Nothing, 0.0#
8345     p = LocalPoint(0.0#, 0.0#, 0.0#)
8346     q = LocalPoint(0.1#, 0.06#, 0.0#)
8347     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8348     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8350     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8351     EndEntity
8352     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8353     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8354     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8356     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8358     doc.SketchManager.InsertSketch True
8359     Set feature = NewestFeature()
8360     Remember "0", feature
8361     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8364     doc.ClearSelection2 True
8365     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8366     Remember "1", feature
8367     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8370     doc.ClearSelection2 True
8371     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8372     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8373     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8374     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8383     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8386     doc.ClearSelection2 True
8387     StartSketch "XY", Nothing, 0.0#
8388     p = LocalPoint(0.0#, 0.0#, 0.0#)
8389     q = LocalPoint(0.1#, 0.06#, 0.0#)
8390     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8391     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8393     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8394     EndEntity
8395     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8396     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8397     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8399     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8401     doc.SketchManager.InsertSketch True
8402     Set feature = NewestFeature()
8403     Remember "0", feature
8404     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8407     doc.ClearSelection2 True
8408     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8409     Remember "1", feature
8410     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8413     doc.ClearSelection2 True
8414     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8415     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8416     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8429     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8432     doc.ClearSelection2 True
8433     StartSketch "XY", Nothing, 0.0#
8434     p = LocalPoint(0.0#, 0.0#, 0.0#)
8435     q = LocalPoint(0.1#, 0.06#, 0.0#)
8436     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8437     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8439     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8440     EndEntity
8441     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8442     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8443     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8445     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8447     doc.SketchManager.InsertSketch True
8448     Set feature = NewestFeature()
8449     Remember "0", feature
8450     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8453     doc.ClearSelection2 True
8454     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8455     Remember "1", feature
8456     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8459     doc.ClearSelection2 True
8460     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8461     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8462     Set flangeEdges(0) = segment
8463     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8464     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8465     Set flangeEdges(1) = segment
8466     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8467     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8468     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8469     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8478     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8481     doc.ClearSelection2 True
8482     StartSketch "XY", Nothing, 0.0#
8483     p = LocalPoint(0.0#, 0.0#, 0.0#)
8484     q = LocalPoint(0.1#, 0.06#, 0.0#)
8485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8486     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8488     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8489     EndEntity
8490     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8491     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8492     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8496     doc.SketchManager.InsertSketch True
8497     Set feature = NewestFeature()
8498     Remember "0", feature
8499     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8502     doc.ClearSelection2 True
8503     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8504     Remember "1", feature
8505     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8508     doc.ClearSelection2 True
8509     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8510     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8511     Set flangeEdges(0) = segment
8512     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8513     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8514     Set flangeEdges(1) = segment
8515     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8516     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8517     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8518     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8527     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8530     doc.ClearSelection2 True
8531     StartSketch "XY", Nothing, 0.0#
8532     p = LocalPoint(0.0#, 0.0#, 0.0#)
8533     q = LocalPoint(0.1#, 0.06#, 0.0#)
8534     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8535     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8537     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8538     EndEntity
8539     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8540     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8541     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8543     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8545     doc.SketchManager.InsertSketch True
8546     Set feature = NewestFeature()
8547     Remember "0", feature
8548     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8549     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8551     doc.ClearSelection2 True
8552     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8553     Remember "1", feature
8554     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8557     doc.ClearSelection2 True
8558     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8559     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8560     Set flangeEdges(0) = segment
8561     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8562     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8563     Set flangeEdges(1) = segment
8564     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8565     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8566     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8567     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
8603     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8606     doc.ClearSelection2 True
8607     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8608     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8609     Set flangeEdges(0) = segment
8610     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8611     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8612     Set flangeEdges(1) = segment
8613     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8614     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8615     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8616     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8625     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8628     doc.ClearSelection2 True
8629     StartSketch "XY", Nothing, 0.0#
8630     p = LocalPoint(0.0#, 0.0#, 0.0#)
8631     q = LocalPoint(0.1#, 0.06#, 0.0#)
8632     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8633     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8635     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8636     EndEntity
8637     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8638     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8639     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8641     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8643     doc.SketchManager.InsertSketch True
8644     Set feature = NewestFeature()
8645     Remember "0", feature
8646     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8649     doc.ClearSelection2 True
8650     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8651     Remember "1", feature
8652     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8655     doc.ClearSelection2 True
8656     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8657     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8658     Set flangeEdges(0) = segment
8659     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8660     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8661     Set flangeEdges(1) = segment
8662     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8663     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8664     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8665     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8674     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8677     doc.ClearSelection2 True
8678     StartSketch "XY", Nothing, 0.0#
8679     p = LocalPoint(0.0#, 0.0#, 0.0#)
8680     q = LocalPoint(0.1#, 0.06#, 0.0#)
8681     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8682     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8684     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8685     EndEntity
8686     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8687     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8688     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8690     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8692     doc.SketchManager.InsertSketch True
8693     Set feature = NewestFeature()
8694     Remember "0", feature
8695     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8698     doc.ClearSelection2 True
8699     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8700     Remember "1", feature
8701     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8704     doc.ClearSelection2 True
8705     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8706     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8707     Set flangeEdges(0) = segment
8708     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8709     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8710     Set flangeEdges(1) = segment
8711     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8712     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8713     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8714     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8723     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8726     doc.ClearSelection2 True
8727     StartSketch "XY", Nothing, 0.0#
8728     p = LocalPoint(0.0#, 0.0#, 0.0#)
8729     q = LocalPoint(0.1#, 0.06#, 0.0#)
8730     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8731     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8733     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8734     EndEntity
8735     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8736     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8737     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8739     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8741     doc.SketchManager.InsertSketch True
8742     Set feature = NewestFeature()
8743     Remember "0", feature
8744     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8747     doc.ClearSelection2 True
8748     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8749     Remember "1", feature
8750     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8753     doc.ClearSelection2 True
8754     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8755     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8756     Remember "2", feature
8757     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8760     doc.ClearSelection2 True
8761     p = Array(0.05#, 0.06#, 0.022#)
8762     p(2) = FlangeTop(p(2), 2, 1)
8763     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8764     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8773     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8776     doc.ClearSelection2 True
8777     StartSketch "XY", Nothing, 0.0#
8778     p = LocalPoint(0.0#, 0.0#, 0.0#)
8779     q = LocalPoint(0.1#, 0.06#, 0.0#)
8780     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8781     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8783     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8784     EndEntity
8785     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8786     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8787     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8791     doc.SketchManager.InsertSketch True
8792     Set feature = NewestFeature()
8793     Remember "0", feature
8794     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8797     doc.ClearSelection2 True
8798     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8799     Remember "1", feature
8800     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
8804     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8805     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8806     Remember "2", feature
8807     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8810     doc.ClearSelection2 True
8811     p = Array(0.05#, 0.06#, 0.022#)
8812     p(2) = FlangeTop(p(2), 2, 1)
8813     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8814     Remember "3", feature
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
8835     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8838     doc.ClearSelection2 True
8839     StartSketch "XY", Nothing, 0.0#
8840     p = LocalPoint(0.0#, 0.0#, 0.0#)
8841     q = LocalPoint(0.1#, 0.06#, 0.0#)
8842     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8843     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8845     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8846     EndEntity
8847     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8848     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8849     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8851     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8853     doc.SketchManager.InsertSketch True
8854     Set feature = NewestFeature()
8855     Remember "0", feature
8856     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8859     doc.ClearSelection2 True
8860     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8861     Remember "1", feature
8862     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8865     doc.ClearSelection2 True
8866     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8867     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8868     Remember "2", feature
8869     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8872     doc.ClearSelection2 True
8873     p = Array(0.05#, 0.06#, 0.022#)
8874     p(2) = FlangeTop(p(2), 2, 1)
8875     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8876     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8885     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     StartSketch "XY", Nothing, 0.0#
8890     p = LocalPoint(0.0#, 0.0#, 0.0#)
8891     q = LocalPoint(0.1#, 0.06#, 0.0#)
8892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8893     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8895     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8896     EndEntity
8897     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8898     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8899     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8903     doc.SketchManager.InsertSketch True
8904     Set feature = NewestFeature()
8905     Remember "0", feature
8906     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8909     doc.ClearSelection2 True
8910     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8911     Remember "1", feature
8912     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8915     doc.ClearSelection2 True
8916     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8917     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8918     Remember "2", feature
8919     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8922     doc.ClearSelection2 True
8923     p = Array(0.05#, 0.06#, 0.022#)
8924     p(2) = FlangeTop(p(2), 2, 1)
8925     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8926     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8935     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8938     doc.ClearSelection2 True
8939     StartSketch "XY", Nothing, 0.0#
8940     p = LocalPoint(0.0#, 0.0#, 0.0#)
8941     q = LocalPoint(0.1#, 0.06#, 0.0#)
8942     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8943     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8945     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8946     EndEntity
8947     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8948     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8949     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8951     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8953     doc.SketchManager.InsertSketch True
8954     Set feature = NewestFeature()
8955     Remember "0", feature
8956     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8959     doc.ClearSelection2 True
8960     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8961     Remember "1", feature
8962     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8965     doc.ClearSelection2 True
8966     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8967     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8968     Set flangeEdges(0) = segment
8969     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8970     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8971     Set flangeEdges(1) = segment
8972     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8973     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8974     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8975     Remember "2", feature
8976     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8979     doc.ClearSelection2 True
8980     Set feature = FoldedFlatPattern()
8981     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8990     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8993     doc.ClearSelection2 True
8994     StartSketch "XY", Nothing, 0.0#
8995     p = LocalPoint(0.0#, 0.0#, 0.0#)
8996     q = LocalPoint(0.1#, 0.06#, 0.0#)
8997     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8998     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9000     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9001     EndEntity
9002     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9003     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9004     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9006     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9008     doc.SketchManager.InsertSketch True
9009     Set feature = NewestFeature()
9010     Remember "0", feature
9011     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9014     doc.ClearSelection2 True
9015     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9016     Remember "1", feature
9017     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9020     doc.ClearSelection2 True
9021     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9022     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
9023     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9032     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     StartSketch "XY", Nothing, 0.0#
9037     p = LocalPoint(0.0#, 0.0#, 0.0#)
9038     q = LocalPoint(0.1#, 0.06#, 0.0#)
9039     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9040     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9042     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9043     EndEntity
9044     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9045     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9046     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9048     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9050     doc.SketchManager.InsertSketch True
9051     Set feature = NewestFeature()
9052     Remember "0", feature
9053     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9056     doc.ClearSelection2 True
9057     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9058     Remember "1", feature
9059     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9062     doc.ClearSelection2 True
9063     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9064     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9065     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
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
9081     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9101     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
9105     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9106     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9107     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9116     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9119     doc.ClearSelection2 True
9120     StartSketch "XY", Nothing, 0.0#
9121     p = LocalPoint(0.0#, 0.0#, 0.0#)
9122     q = LocalPoint(0.1#, 0.06#, 0.0#)
9123     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9124     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9126     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9127     EndEntity
9128     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9129     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9130     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9132     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9134     doc.SketchManager.InsertSketch True
9135     Set feature = NewestFeature()
9136     Remember "0", feature
9137     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9138     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9140     doc.ClearSelection2 True
9141     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9142     Remember "1", feature
9143     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9146     doc.ClearSelection2 True
9147     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9148     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9149     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9157     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9160     doc.ClearSelection2 True
9161     StartSketch "XY", Nothing, 0.0#
9162     p = LocalPoint(0.0#, 0.0#, 0.0#)
9163     q = LocalPoint(0.1#, 0.06#, 0.0#)
9164     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9165     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9167     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9168     EndEntity
9169     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9170     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9171     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9173     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9175     doc.SketchManager.InsertSketch True
9176     Set feature = NewestFeature()
9177     Remember "0", feature
9178     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9181     doc.ClearSelection2 True
9182     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9183     Remember "1", feature
9184     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9187     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9189     doc.ClearSelection2 True
9190     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9191     Set feature = BreakCornerFeature(0.003#)
9192     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9200     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9203     doc.ClearSelection2 True
9204     StartSketch "XY", Nothing, 0.0#
9205     p = LocalPoint(0.0#, 0.0#, 0.0#)
9206     q = LocalPoint(0.1#, 0.06#, 0.0#)
9207     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9208     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9210     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9211     EndEntity
9212     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9213     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9214     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9216     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9218     doc.SketchManager.InsertSketch True
9219     Set feature = NewestFeature()
9220     Remember "0", feature
9221     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9224     doc.ClearSelection2 True
9225     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9226     Remember "1", feature
9227     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9230     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9232     doc.ClearSelection2 True
9233     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9234     Set feature = BreakCornerFeature(0.005#)
9235     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9243     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9246     doc.ClearSelection2 True
9247     StartSketch "XY", Nothing, 0.0#
9248     p = LocalPoint(0.0#, 0.0#, 0.0#)
9249     q = LocalPoint(0.1#, 0.06#, 0.0#)
9250     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9251     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9253     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9254     EndEntity
9255     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9256     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9257     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9259     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9261     doc.SketchManager.InsertSketch True
9262     Set feature = NewestFeature()
9263     Remember "0", feature
9264     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9267     doc.ClearSelection2 True
9268     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9269     Remember "1", feature
9270     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9273     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9275     doc.ClearSelection2 True
9276     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9277     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9278     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9279     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9280     Set feature = BreakCornerFeature(0.003#)
9281     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9290     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9293     doc.ClearSelection2 True
9294     StartSketch "XY", Nothing, 0.0#
9295     p = LocalPoint(0.0#, 0.0#, 0.0#)
9296     q = LocalPoint(0.1#, 0.06#, 0.0#)
9297     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9298     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9300     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9301     EndEntity
9302     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9303     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9304     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9306     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9308     doc.SketchManager.InsertSketch True
9309     Set feature = NewestFeature()
9310     Remember "0", feature
9311     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9314     doc.ClearSelection2 True
9315     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9316     Remember "1", feature
9317     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9320     doc.ClearSelection2 True
9321     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9322     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9324     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9325     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9336     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9339     doc.ClearSelection2 True
9340     StartSketch "XY", Nothing, 0.0#
9341     p = LocalPoint(0.0#, 0.0#, 0.0#)
9342     q = LocalPoint(0.1#, 0.06#, 0.0#)
9343     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9344     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9346     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9347     EndEntity
9348     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9349     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9350     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9354     doc.SketchManager.InsertSketch True
9355     Set feature = NewestFeature()
9356     Remember "0", feature
9357     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9360     doc.ClearSelection2 True
9361     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9362     Remember "1", feature
9363     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9366     doc.ClearSelection2 True
9367     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9368     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9370     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9371     Remember "hole", feature
9372     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9375     doc.ClearSelection2 True
9376     Set axis1 = WorldAxis(1, 0, 0)
9377     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9379     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9381     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9383     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9384     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9386     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9388     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9389     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9400     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9403     doc.ClearSelection2 True
9404     StartSketch "XY", Nothing, 0.0#
9405     p = LocalPoint(0.0#, 0.0#, 0.0#)
9406     q = LocalPoint(0.1#, 0.06#, 0.0#)
9407     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9408     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9410     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9411     EndEntity
9412     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9413     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9414     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9416     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9418     doc.SketchManager.InsertSketch True
9419     Set feature = NewestFeature()
9420     Remember "0", feature
9421     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9424     doc.ClearSelection2 True
9425     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9426     Remember "1", feature
9427     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9430     doc.ClearSelection2 True
9431     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9432     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9434     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9435     Remember "hole", feature
9436     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9439     doc.ClearSelection2 True
9440     Set axis1 = WorldAxis(1, 0, 0)
9441     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9445     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9447     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9448     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9450     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9452     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9453     Remember "pattern", feature
9454     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9457     doc.ClearSelection2 True
9458     Set feature = ReferencePlane("YZ", 0.05#)
9459     Remember "4", feature
9460     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9463     doc.ClearSelection2 True
9464     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9466     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9468     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9469     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9471     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9472     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9474     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9476     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9477     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9488     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9491     doc.ClearSelection2 True
9492     StartSketch "XY", Nothing, 0.0#
9493     p = LocalPoint(0.0#, 0.0#, 0.0#)
9494     q = LocalPoint(0.1#, 0.06#, 0.0#)
9495     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9496     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9498     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9499     EndEntity
9500     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9501     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9502     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9504     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9506     doc.SketchManager.InsertSketch True
9507     Set feature = NewestFeature()
9508     Remember "0", feature
9509     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9512     doc.ClearSelection2 True
9513     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9514     Remember "1", feature
9515     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9518     doc.ClearSelection2 True
9519     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9520     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9522     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9523     Remember "hole", feature
9524     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9527     doc.ClearSelection2 True
9528     Set axis1 = WorldAxis(1, 0, 0)
9529     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9531     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9533     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9535     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9536     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9538     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9540     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9541     Remember "pattern", feature
9542     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9545     doc.ClearSelection2 True
9546     Set feature = ReferencePlane("YZ", 0.05#)
9547     Remember "4", feature
9548     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9549     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9551     doc.ClearSelection2 True
9552     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9556     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9557     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9559     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9560     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9562     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9564     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9565     Remember "5", feature
9566     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9569     doc.ClearSelection2 True
9570     Set feature = FoldedFlatPattern()
9571     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9577     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9580     doc.ClearSelection2 True
9581     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9582     Set feature = InsertComponent("P01a", "block", transform, True)
9583     Remember "0", feature
9584     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9587     doc.ClearSelection2 True
9588     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9589     Set feature = InsertComponent("P02a", "ring", transform, False)
9590     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9596     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9599     doc.ClearSelection2 True
9600     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9601     Set feature = InsertComponent("P01a", "block", transform, True)
9602     Remember "0", feature
9603     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9606     doc.ClearSelection2 True
9607     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9608     Set feature = InsertComponent("P02a", "ring", transform, False)
9609     Remember "1", feature
9610     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9613     doc.ClearSelection2 True
9614     Set feature = components("block")
9615     Ground feature, False
9616     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9622     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9625     doc.ClearSelection2 True
9626     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9627     Set feature = InsertComponent("P01a", "block", transform, True)
9628     Remember "0", feature
9629     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9632     doc.ClearSelection2 True
9633     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9634     Set feature = InsertComponent("P02a", "ring", transform, False)
9635     Remember "1", feature
9636     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9639     doc.ClearSelection2 True
9640     Set feature = components("ring")
9641     Ground feature, True
9642     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9648     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9651     doc.ClearSelection2 True
9652     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9653     Set feature = InsertComponent("P01a", "block", transform, True)
9654     Remember "0", feature
9655     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9658     doc.ClearSelection2 True
9659     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9660     Set feature = InsertComponent("P02a", "ring", transform, False)
9661     Remember "1", feature
9662     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9665     doc.ClearSelection2 True
9666     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9668     feature.Visible = 0
9669     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9675     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9678     doc.ClearSelection2 True
9679     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9680     Set feature = InsertComponent("P01a", "block", transform, True)
9681     Remember "0", feature
9682     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9685     doc.ClearSelection2 True
9686     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9687     Set feature = InsertComponent("P02a", "ring", transform, False)
9688     Remember "1", feature
9689     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9692     doc.ClearSelection2 True
9693     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9695     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9696     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9702     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9705     doc.ClearSelection2 True
9706     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9707     Set feature = InsertComponent("P01a", "block", transform, True)
9708     Remember "0", feature
9709     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9712     doc.ClearSelection2 True
9713     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9714     Set feature = InsertComponent("P02a", "ring", transform, False)
9715     Remember "1", feature
9716     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9719     doc.ClearSelection2 True
9720     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9722     doc.ClearSelection2 True
9723     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9724     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9725     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9726     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9732     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9733     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9735     doc.ClearSelection2 True
9736     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9737     Set feature = InsertComponent("P01a", "block", transform, True)
9738     Remember "0", feature
9739     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9740     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9742     doc.ClearSelection2 True
9743     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9744     Set feature = InsertComponent("P02a", "ring", transform, False)
9745     Remember "1", feature
9746     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9749     doc.ClearSelection2 True
9750     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9752     doc.ClearSelection2 True
9753     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9754     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9755     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9756     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9762     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9765     doc.ClearSelection2 True
9766     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9767     Set feature = InsertComponent("P01a", "block", transform, True)
9768     Remember "0", feature
9769     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9772     doc.ClearSelection2 True
9773     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9774     Set feature = InsertComponent("P02a", "ring", transform, False)
9775     Remember "1", feature
9776     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9779     doc.ClearSelection2 True
9780     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9782     doc.ClearSelection2 True
9783     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9784     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9785     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9786     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9792     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9795     doc.ClearSelection2 True
9796     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9797     Set feature = InsertComponent("P01a", "block", transform, True)
9798     Remember "0", feature
9799     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9802     doc.ClearSelection2 True
9803     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9804     Set feature = InsertComponent("P02a", "ring", transform, False)
9805     Remember "1", feature
9806     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9809     doc.ClearSelection2 True
9810     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9812     doc.ClearSelection2 True
9813     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9814     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9815     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9816     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9822     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9825     doc.ClearSelection2 True
9826     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9827     Set feature = InsertComponent("P01a", "block", transform, True)
9828     Remember "0", feature
9829     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9832     doc.ClearSelection2 True
9833     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9834     Set feature = InsertComponent("P02a", "ring", transform, False)
9835     Remember "1", feature
9836     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9839     doc.ClearSelection2 True
9840     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9842     doc.ClearSelection2 True
9843     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9844     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9845     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9846     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9852     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9855     doc.ClearSelection2 True
9856     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9857     Set feature = InsertComponent("P01a", "block", transform, True)
9858     Remember "0", feature
9859     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9862     doc.ClearSelection2 True
9863     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9864     Set feature = InsertComponent("P02a", "ring", transform, False)
9865     Remember "1", feature
9866     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9869     doc.ClearSelection2 True
9870     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9872     doc.ClearSelection2 True
9873     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9874     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9875     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9876     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9882     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9885     doc.ClearSelection2 True
9886     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9887     Set feature = InsertComponent("P03a", "P03a", transform, True)
9888     Remember "0", feature
9889     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9892     doc.ClearSelection2 True
9893     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9894     Set feature = InsertComponent("P16a", "P16a", transform, False)
9895     Remember "1", feature
9896     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9899     doc.ClearSelection2 True
9900     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9902     doc.ClearSelection2 True
9903     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9904     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9905     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9906     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9908     doc.ClearSelection2 True
9909     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9910     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9911     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9912     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9918     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9921     doc.ClearSelection2 True
9922     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9923     Set feature = InsertComponent("P03a", "P03a", transform, True)
9924     Remember "0", feature
9925     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9928     doc.ClearSelection2 True
9929     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9930     Set feature = InsertComponent("P16a", "P16a", transform, False)
9931     Remember "1", feature
9932     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9935     doc.ClearSelection2 True
9936     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9938     doc.ClearSelection2 True
9939     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9940     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9941     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9942     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9944     doc.ClearSelection2 True
9945     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9946     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9947     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9948     Remember "2", feature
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
9960     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9963     doc.ClearSelection2 True
9964     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9965     Set feature = InsertComponent("P01a", "P01a", transform, True)
9966     Remember "0", feature
9967     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9970     doc.ClearSelection2 True
9971     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9972     Set feature = InsertComponent("P16a", "P16a", transform, False)
9973     Remember "1", feature
9974     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9977     doc.ClearSelection2 True
9978     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9979     tangentTry = 0
9980     tangentAlign = 1
9981     tangentLog = ""
9982     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9984         doc.ClearSelection2 True
9985         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9986         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9987         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9988         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9989         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9990         If tangentOk Then Exit Do
9991         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9992         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9994         doc.EditUndo2 1
9995         tangentAlign = 1 - tangentAlign
9996         tangentTry = tangentTry + 1
    Loop
9998     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9999     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10000     Remember "2", feature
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
10012     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10017     Set feature = InsertComponent("P01a", "P01a", transform, True)
10018     Remember "0", feature
10019     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10022     doc.ClearSelection2 True
10023     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10024     Set feature = InsertComponent("P16a", "P16a", transform, False)
10025     Remember "1", feature
10026     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10029     doc.ClearSelection2 True
10030     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10031     tangentTry = 0
10032     tangentAlign = 0
10033     tangentLog = ""
10034     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10036         doc.ClearSelection2 True
10037         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10038         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10039         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10040         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10041         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10042         If tangentOk Then Exit Do
10043         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10044         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10046         doc.EditUndo2 1
10047         tangentAlign = 1 - tangentAlign
10048         tangentTry = tangentTry + 1
    Loop
10050     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10051     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10052     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10061     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10064     doc.ClearSelection2 True
10065     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10066     Set feature = InsertComponent("P01a", "block", transform, True)
10067     Remember "0", feature
10068     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10071     doc.ClearSelection2 True
10072     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10073     Set feature = InsertComponent("P02a", "ring", transform, False)
10074     Remember "1", feature
10075     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10078     doc.ClearSelection2 True
10079     Set axis1 = WorldAxis(1, 0, 0)
10080     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10082     doc.ClearSelection2 True
10083     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10085     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10087     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10089     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10091     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10093     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10095     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10096     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10105     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10108     doc.ClearSelection2 True
10109     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10110     Set feature = InsertComponent("P01a", "block", transform, True)
10111     Remember "0", feature
10112     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10115     doc.ClearSelection2 True
10116     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10117     Set feature = InsertComponent("P02a", "ring", transform, False)
10118     Remember "1", feature
10119     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10122     doc.ClearSelection2 True
10123     Set axis1 = WorldAxis(1, 0, 0)
10124     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10126     doc.ClearSelection2 True
10127     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10129     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10131     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10133     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10135     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10137     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10139     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10140     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10146     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10149     doc.ClearSelection2 True
10150     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10151     Set feature = InsertComponent("P01a", "block", transform, True)
10152     Remember "0", feature
10153     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10156     doc.ClearSelection2 True
10157     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10158     Set feature = InsertComponent("P02a", "ring", transform, False)
10159     Remember "1", feature
10160     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10163     doc.ClearSelection2 True
10164     AddConfigurationState "second", Array("ring"), "master"
10165     Set feature = lastFeature
10166     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10172     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10175     doc.ClearSelection2 True
10176     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10177     Set feature = InsertComponent("P01a", "block", transform, True)
10178     Remember "0", feature
10179     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10182     doc.ClearSelection2 True
10183     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10184     Set feature = InsertComponent("P02a", "ring", transform, False)
10185     Remember "1", feature
10186     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10189     doc.ClearSelection2 True
10190     AddConfigurationState "second", Array("ring"), "second"
10191     Set feature = lastFeature
10192     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10198     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10201     doc.ClearSelection2 True
10202     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10203     Set feature = InsertComponent("P01a", "block", transform, True)
10204     Remember "0", feature
10205     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10208     doc.ClearSelection2 True
10209     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10210     Set feature = InsertComponent("P02a", "ring", transform, False)
10211     Remember "1", feature
10212     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10215     doc.ClearSelection2 True
10216     AddDisplayStateState "View1", Array("ring"), "Default"
10217     Set feature = lastFeature
10218     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10224     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10227     doc.ClearSelection2 True
10228     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10229     Set feature = InsertComponent("P01a", "block", transform, True)
10230     Remember "0", feature
10231     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10234     doc.ClearSelection2 True
10235     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10236     Set feature = InsertComponent("P02a", "ring", transform, False)
10237     Remember "1", feature
10238     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10241     doc.ClearSelection2 True
10242     AddDisplayStateState "View1", Array("ring"), "View1"
10243     Set feature = lastFeature
10244     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10251     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10254     doc.ClearSelection2 True
10255     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10256     Set feature = InsertComponent("P01a", "block", transform, True)
10257     Remember "0", feature
10258     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10261     doc.ClearSelection2 True
10262     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10263     Set feature = InsertComponent("P02a", "ring", transform, False)
10264     Remember "1", feature
10265     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10268     doc.ClearSelection2 True
10269     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10271     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10273     doc.GraphicsRedraw2
10274     Set feature = lastFeature
10275     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10282     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10285     doc.ClearSelection2 True
10286     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10287     Set feature = InsertComponent("P01a", "block", transform, True)
10288     Remember "0", feature
10289     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10292     doc.ClearSelection2 True
10293     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10294     Set feature = InsertComponent("P02a", "ring", transform, False)
10295     Remember "1", feature
10296     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10299     doc.ClearSelection2 True
10300     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10302     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10304     doc.GraphicsRedraw2
10305     Set feature = lastFeature
10306     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10313     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10316     doc.ClearSelection2 True
10317     StartSketch "XZ", Nothing, 0.0#
10318     p = LocalPoint(0.0#, 0.0#, 0.0#)
10319     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10320     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10322     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10323     EndEntity
10324     Require segment, "Sketch entity creation failed"
10325     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10329     doc.SketchManager.InsertSketch True
10330     Set feature = NewestFeature()
10331     Remember "axis_circle", feature
10332     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10335     doc.ClearSelection2 True
10336     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10337     Remember "curve", feature
10338     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10341     doc.ClearSelection2 True
10342     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10343     Remember "profile_plane", feature
10344     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10347     doc.ClearSelection2 True
10348     StartSketchOnFeature Ref("profile_plane")
10349     VerifyProfilePlane
10350     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10351     ProfileCentre p
10352     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10353     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10355     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10356     EndEntity
10357     Require segment, "Sketch entity creation failed"
10358     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10359     PierceCircle segment, Ref("curve")
10360     profileCircleRadius = 0.001#
10361     DiagCircleCentre segment
10362     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10364     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10366     doc.SketchManager.InsertSketch True
10367     Set feature = NewestFeature()
10368     Remember "profile", feature
10369     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10372     doc.ClearSelection2 True
10373     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10374     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10381     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10384     doc.ClearSelection2 True
10385     StartSketch "XZ", Nothing, 0.0#
10386     p = LocalPoint(0.0#, 0.0#, 0.0#)
10387     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10388     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10390     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10391     EndEntity
10392     Require segment, "Sketch entity creation failed"
10393     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10395     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10397     doc.SketchManager.InsertSketch True
10398     Set feature = NewestFeature()
10399     Remember "axis_circle", feature
10400     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10403     doc.ClearSelection2 True
10404     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10405     Remember "curve", feature
10406     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10409     doc.ClearSelection2 True
10410     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10411     Remember "profile_plane", feature
10412     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10415     doc.ClearSelection2 True
10416     StartSketchOnFeature Ref("profile_plane")
10417     VerifyProfilePlane
10418     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10419     ProfileCentre p
10420     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10421     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10423     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10424     EndEntity
10425     Require segment, "Sketch entity creation failed"
10426     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10427     PierceCircle segment, Ref("curve")
10428     profileCircleRadius = 0.001#
10429     DiagCircleCentre segment
10430     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10432     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10434     doc.SketchManager.InsertSketch True
10435     Set feature = NewestFeature()
10436     Remember "profile", feature
10437     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10440     doc.ClearSelection2 True
10441     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10442     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10449     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10452     doc.ClearSelection2 True
10453     StartSketch "XZ", Nothing, 0.0#
10454     p = LocalPoint(0.0#, 0.0#, 0.0#)
10455     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10456     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10458     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10459     EndEntity
10460     Require segment, "Sketch entity creation failed"
10461     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10463     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10465     doc.SketchManager.InsertSketch True
10466     Set feature = NewestFeature()
10467     Remember "axis_circle", feature
10468     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10471     doc.ClearSelection2 True
10472     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10473     Remember "curve", feature
10474     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10477     doc.ClearSelection2 True
10478     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10479     Remember "profile_plane", feature
10480     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10483     doc.ClearSelection2 True
10484     StartSketchOnFeature Ref("profile_plane")
10485     VerifyProfilePlane
10486     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10487     ProfileCentre p
10488     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10489     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10491     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10492     EndEntity
10493     Require segment, "Sketch entity creation failed"
10494     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10495     PierceCircle segment, Ref("curve")
10496     profileCircleRadius = 0.001#
10497     DiagCircleCentre segment
10498     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10500     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10502     doc.SketchManager.InsertSketch True
10503     Set feature = NewestFeature()
10504     Remember "profile", feature
10505     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10508     doc.ClearSelection2 True
10509     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10510     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10517     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10520     doc.ClearSelection2 True
10521     StartSketch "XZ", Nothing, 0.0#
10522     p = LocalPoint(0.0#, 0.0#, 0.0#)
10523     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10524     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10526     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10527     EndEntity
10528     Require segment, "Sketch entity creation failed"
10529     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10531     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10533     doc.SketchManager.InsertSketch True
10534     Set feature = NewestFeature()
10535     Remember "axis_circle", feature
10536     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10539     doc.ClearSelection2 True
10540     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10541     Remember "curve", feature
10542     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10545     doc.ClearSelection2 True
10546     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10547     Remember "profile_plane", feature
10548     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10549     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10551     doc.ClearSelection2 True
10552     StartSketchOnFeature Ref("profile_plane")
10553     VerifyProfilePlane
10554     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10555     ProfileCentre p
10556     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10557     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10559     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10560     EndEntity
10561     Require segment, "Sketch entity creation failed"
10562     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10563     PierceCircle segment, Ref("curve")
10564     profileCircleRadius = 0.001#
10565     DiagCircleCentre segment
10566     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10570     doc.SketchManager.InsertSketch True
10571     Set feature = NewestFeature()
10572     Remember "profile", feature
10573     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10576     doc.ClearSelection2 True
10577     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10578     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10585     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10588     doc.ClearSelection2 True
10589     StartSketch "XZ", Nothing, 0.0#
10590     p = LocalPoint(0.0#, 0.0#, 0.0#)
10591     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10592     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10594     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10595     EndEntity
10596     Require segment, "Sketch entity creation failed"
10597     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10601     doc.SketchManager.InsertSketch True
10602     Set feature = NewestFeature()
10603     Remember "axis_circle", feature
10604     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10607     doc.ClearSelection2 True
10608     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10609     Remember "curve", feature
10610     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10613     doc.ClearSelection2 True
10614     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10615     Remember "profile_plane", feature
10616     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10619     doc.ClearSelection2 True
10620     StartSketchOnFeature Ref("profile_plane")
10621     VerifyProfilePlane
10622     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10623     ProfileCentre p
10624     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10625     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10627     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10628     EndEntity
10629     Require segment, "Sketch entity creation failed"
10630     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10631     PierceCircle segment, Ref("curve")
10632     profileCircleRadius = 0.001#
10633     DiagCircleCentre segment
10634     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10636     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10638     doc.SketchManager.InsertSketch True
10639     Set feature = NewestFeature()
10640     Remember "profile", feature
10641     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10644     doc.ClearSelection2 True
10645     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10646     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10653     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10656     doc.ClearSelection2 True
10657     StartSketch "XZ", Nothing, 0.0#
10658     p = LocalPoint(0.0#, 0.0#, 0.0#)
10659     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10660     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10662     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10663     EndEntity
10664     Require segment, "Sketch entity creation failed"
10665     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10667     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10669     doc.SketchManager.InsertSketch True
10670     Set feature = NewestFeature()
10671     Remember "axis_circle", feature
10672     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10675     doc.ClearSelection2 True
10676     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10677     Remember "curve", feature
10678     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10681     doc.ClearSelection2 True
10682     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10683     Remember "profile_plane", feature
10684     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10687     doc.ClearSelection2 True
10688     StartSketchOnFeature Ref("profile_plane")
10689     VerifyProfilePlane
10690     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10691     ProfileCentre p
10692     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10693     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10695     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10696     EndEntity
10697     Require segment, "Sketch entity creation failed"
10698     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10699     PierceCircle segment, Ref("curve")
10700     profileCircleRadius = 0.001#
10701     DiagCircleCentre segment
10702     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10704     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10706     doc.SketchManager.InsertSketch True
10707     Set feature = NewestFeature()
10708     Remember "profile", feature
10709     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10712     doc.ClearSelection2 True
10713     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10714     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10721     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10724     doc.ClearSelection2 True
10725     StartSketch "XZ", Nothing, 0.0#
10726     p = LocalPoint(0.0#, 0.0#, 0.0#)
10727     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10728     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10730     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10731     EndEntity
10732     Require segment, "Sketch entity creation failed"
10733     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10737     doc.SketchManager.InsertSketch True
10738     Set feature = NewestFeature()
10739     Remember "axis_circle", feature
10740     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10743     doc.ClearSelection2 True
10744     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10745     Remember "curve", feature
10746     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10749     doc.ClearSelection2 True
10750     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10751     Remember "profile_plane", feature
10752     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10755     doc.ClearSelection2 True
10756     StartSketchOnFeature Ref("profile_plane")
10757     VerifyProfilePlane
10758     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10759     ProfileCentre p
10760     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10761     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10763     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10764     EndEntity
10765     Require segment, "Sketch entity creation failed"
10766     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10767     PierceCircle segment, Ref("curve")
10768     profileCircleRadius = 0.001#
10769     DiagCircleCentre segment
10770     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10772     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10774     doc.SketchManager.InsertSketch True
10775     Set feature = NewestFeature()
10776     Remember "profile", feature
10777     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10780     doc.ClearSelection2 True
10781     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10782     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10789     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10792     doc.ClearSelection2 True
10793     StartSketch "XZ", Nothing, 0.0#
10794     p = LocalPoint(0.0#, 0.0#, 0.0#)
10795     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10796     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10798     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10799     EndEntity
10800     Require segment, "Sketch entity creation failed"
10801     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10803     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10805     doc.SketchManager.InsertSketch True
10806     Set feature = NewestFeature()
10807     Remember "axis_circle", feature
10808     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10811     doc.ClearSelection2 True
10812     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10813     Remember "curve", feature
10814     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10817     doc.ClearSelection2 True
10818     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10819     Remember "profile_plane", feature
10820     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10823     doc.ClearSelection2 True
10824     StartSketchOnFeature Ref("profile_plane")
10825     VerifyProfilePlane
10826     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10827     ProfileCentre p
10828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10829     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10831     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10832     EndEntity
10833     Require segment, "Sketch entity creation failed"
10834     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10835     PierceCircle segment, Ref("curve")
10836     profileCircleRadius = 0.001#
10837     DiagCircleCentre segment
10838     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10840     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10842     doc.SketchManager.InsertSketch True
10843     Set feature = NewestFeature()
10844     Remember "profile", feature
10845     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10848     doc.ClearSelection2 True
10849     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10850     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10859     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10862     doc.ClearSelection2 True
10863     StartSketch "XZ", Nothing, 0.0#
10864     p = LocalPoint(0.0#, 0.0#, 0.0#)
10865     q = LocalPoint(0.04#, 0.0#, 0.0#)
10866     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10867     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10869     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10870     EndEntity
10871     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10873     segment.ConstructionGeometry = False
10874     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10875     p = LocalPoint(0.04#, 0.0#, 0.0#)
10876     q = LocalPoint(0.04#, 0.0#, 0.005#)
10877     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10878     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10880     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10881     EndEntity
10882     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10884     segment.ConstructionGeometry = False
10885     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10886     p = LocalPoint(0.04#, 0.0#, 0.005#)
10887     q = LocalPoint(0.005#, 0.0#, 0.005#)
10888     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10889     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10891     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10892     EndEntity
10893     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10895     segment.ConstructionGeometry = False
10896     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10897     p = LocalPoint(0.005#, 0.0#, 0.005#)
10898     q = LocalPoint(0.005#, 0.0#, 0.03#)
10899     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10900     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10902     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10903     EndEntity
10904     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10906     segment.ConstructionGeometry = False
10907     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10908     p = LocalPoint(0.005#, 0.0#, 0.03#)
10909     q = LocalPoint(0.0#, 0.0#, 0.03#)
10910     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10911     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10913     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10914     EndEntity
10915     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10917     segment.ConstructionGeometry = False
10918     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10919     p = LocalPoint(0.0#, 0.0#, 0.03#)
10920     q = LocalPoint(0.0#, 0.0#, 0.0#)
10921     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10922     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10924     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10925     EndEntity
10926     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10928     segment.ConstructionGeometry = False
10929     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10931     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10933     doc.SketchManager.InsertSketch True
10934     Set feature = NewestFeature()
10935     Remember "0", feature
10936     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10939     doc.ClearSelection2 True
10940     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10942     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10944     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10945     Remember "1", feature
10946     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10949     doc.ClearSelection2 True
10950     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10951     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10953     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10954     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10959     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10962     doc.ClearSelection2 True
10963     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10964     Set feature = doc
10965     Remember "0", feature
End Sub
