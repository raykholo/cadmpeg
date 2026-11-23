Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.23.3 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.23.3"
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
888                 entry = ProbeEntry(itemName, False, failure, probeNote)
889                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
890                 If Len(summary) > 0 Then summary = summary & " | "
891                 summary = summary & itemName & ": " & failure
892                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
895         If k <= 20 Then
896             If Len(probesJson) > 0 Then probesJson = probesJson & ","
897             probesJson = probesJson & entry
        End If
    Next k
900     If kept Then
901         status = "ok"
902         Set mitigations = keptMitigations
903         Set primaryFailures = keptPrimary
904         Set fallbackSuccesses = keptFallback
    Else
906         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
913     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
914     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
919     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
921     TryTopologySelect = topology.Select4(appendSelection, data)
922     Exit Function
Failed:
924     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
929     If swMajor < 34 And Not always Then Exit Sub
930     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
931     mitigations(itemName) = mitigations(itemName) + 1
932     If primaryFailed Then
933         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
934         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
935         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
941     For Each itemName In mitigations.Keys
942         If Len(entries) > 0 Then entries = entries & " "
943         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
944         If primaryFailures.Exists(itemName) Then
945             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
948     If Len(entries) = 0 Then entries = "none"
949     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
954     For Each itemName In mitigations.Keys
955         If Len(entries) > 0 Then entries = entries & ","
956         counts = "{""count"":" & CStr(mitigations(itemName))
957         If primaryFailures.Exists(itemName) Then
958             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
960         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
962     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
967     channel = FreeFile
968     Open folder & "\FixtureBuilder.log" For Append As #channel
969     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
972     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
977     Set fs = CreateObject("Scripting.FileSystemObject")
978     If Len(tried) > 0 Then tried = tried & "; "
979     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
981     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
988     Set fs = CreateObject("Scripting.FileSystemObject")
989     Select Case kind
        Case "part"
991             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
993             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
995             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
997     If Len(override) > 0 Then
998         candidate = TryTemplate(override, tried)
999         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1002     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1003     If Len(defaultTemplate) > 0 Then
1004         candidate = TryTemplate(defaultTemplate, tried)
1005         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1008     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
1010     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
1012     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1014     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1016     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1018     extension = fs.GetExtensionName(filename)
1019     For Each folder In Split(folders, ";")
1020         folder = Trim$(CStr(folder))
1021         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1023             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1024             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1026             match = fs.BuildPath(folder, "*." & extension)
1027             If Len(tried) > 0 Then tried = tried & "; "
1028             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1030             If fs.FolderExists(folder) Then
1031                 match = Dir$(match)
1032                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1034                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1035                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1036                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1041     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1045     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1051     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1052     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1058     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1060     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1062     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1064     Set manager = doc.Extension.CustomPropertyManager("")
1065     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1067         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1069         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1072     configs = doc.GetConfigurationNames()
1073     If Not IsEmpty(configs) Then
1074         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1076             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1077             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1079                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1081                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1089     text = Replace(text, "\", "\\")
1090     text = Replace(text, Chr$(34), "\" & Chr$(34))
1091     text = Replace(text, vbCr, "\r")
1092     text = Replace(text, vbLf, "\n")
1093     text = Replace(text, vbTab, "\t")
1094     For code = 0 To 31
1095         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1097     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1102     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1103     Set regex = CreateObject("VBScript.RegExp")
1104     regex.Global = True
1105     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1106     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1111     Set stream = CreateObject("ADODB.Stream")
1112     stream.Type = 2
1113     stream.Charset = "utf-8"
1114     stream.Open
1115     stream.WriteText text
1116     stream.Position = 0
1117     stream.Type = 1
1118     stream.Position = 3
1119     Set binaryStream = CreateObject("ADODB.Stream")
1120     binaryStream.Type = 1
1121     binaryStream.Open
1122     stream.CopyTo binaryStream
1123     binaryStream.SaveToFile path, 2
1124     binaryStream.Close
1125     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1129     If itemName = "last" Then
1130         Set Ref = lastFeature
    Else
1132         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1137     Require feature, "Feature API returned no feature"
1138     Set lastFeature = feature
1139     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1141     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1145     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1149     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1155     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1157     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1159     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1162     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1164     If TypeOf entity Is SldWorks.SketchSegment Then
1165         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1167         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1169         Set topology = entity
1170         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1174             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1175             selected = TryTopologySelect(topology, appendSelection, data)
1176             afterSelect = before
1177             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1179                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1180                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1181                 If Select4Grew(appendSelection, before, afterSelect) Then
1182                     RecordMitigation "select4-false-but-selected", True
1183                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1184                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1189             selected = topology.Select4(appendSelection, data)
        End If
1191         If Not selected Then
1192             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1193             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1195             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1196                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1198             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1206     If appendSelection Then
1207         Select4Grew = (after = before + 1)
    Else
1209         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1218     If Not appendSelection Then Exit Function
1219     RecordMitigation "multiselect2-append-count", True
1220     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1221     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1222     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1223     If after <> before + 1 Then Exit Function
1224     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1225     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1231     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1232     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1233     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1234     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1241     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1243     bodies = PartDocument(doc).GetBodies2(0, False)
1244     If Not IsEmpty(bodies) Then
1245         For Each body In bodies
1246             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1248                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1251                 entities = body.GetEdges()
            End If
1253             If Not IsEmpty(entities) Then
1254                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1256                     closeFlag = entity.GetClosestPointOn(x, y, z)
1257                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1258                     matches = False
1259                     If distance <= 0.0000001 ^ 2 Then
1260                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1262                             normal = entity.Normal
1263                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1266                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1268                             tangent = curve.Evaluate2(closeFlag(3), 1)
1269                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1270                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1273                     If matches Then
1274                         count = count + 1
1275                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1281     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1287     doc.ClearSelection2 True
1288     If Not face Is Nothing Then
1289         sketchPlane = "face"
1290         Pick face, False, 0
    Else
1292         sketchPlane = plane
1293         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1295         Set feature = doc.FirstFeature()
1296         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1298             If feature.GetTypeName2() = "RefPlane" Then
1299                 If count = wanted Then Exit Do
1300                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1303             Set feature = feature.GetNextFeature()
        Loop
1305         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1307         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1308         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1310             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1311             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1313             doc.ClearSelection2 True
1314             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1316             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1320     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1322     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1327     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1329     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1330     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1331     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1333     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1335     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1336     Require active, "Assembly activation failed"
1337     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1339     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1340     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1342     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1343     Set components(itemName) = component
1344     Ground component, grounded
1345     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1350     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1352     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1353     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1355         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1358         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1364     Set assemblyDoc = doc
1365     On Error GoTo Failed
1366     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1368     Set doc = component.GetModelDoc2()
1369     Require doc, "Component model is not loaded"
1370     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1371     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1373     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1374     Require ComponentGeom, "Component entity mapping failed"
1375     Exit Function
Failed:
1377     message = "(line " & CStr(Erl) & "): " & Err.Description
1378     Set doc = assemblyDoc
1379     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1387     If Left$(probeCandidate, 4) <> "face" Then
1388         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1389         Exit Function
    End If
1391     Set assemblyDoc = doc
1392     On Error GoTo Failed
1393     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1395     Set doc = component.GetModelDoc2()
1396     Require doc, "Component model is not loaded"
1397     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1398     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1400     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1402     faces = edge.GetTwoAdjacentFaces2()
1403     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1404     For i = LBound(faces) To UBound(faces)
1405         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1407         normal = face.Normal
1408         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1410         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1411             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1412             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1414                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1415                 Exit For
            End If
        End If
    Next i
1419     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1420     Exit Function
Failed:
1422     message = "(line " & CStr(Erl) & "): " & Err.Description
1423     Set doc = assemblyDoc
1424     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1429     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1433     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1439     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1440     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1444         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1446         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1447         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1448         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1449         upper = 0#
1450         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1452         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1453         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1456     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1457     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1467     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1469     bodies = PartDocument(doc).GetBodies2(0, False)
1470     If Not IsEmpty(bodies) Then
1471         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1473             entities = body.GetFaces()
1474             If Not IsEmpty(entities) Then
1475                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1477                     closeFlag = entity.GetClosestPointOn(x, y, z)
1478                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1480                         Set surface = entity.GetSurface()
1481                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1483                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1485                                 params = surface.CylinderParams
1486                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1487                                 If length > 0 Then
1488                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1489                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1490                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1491                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1492                                     If size > 0.000000001 Then
1493                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1494                                             count = count + 1
1495                                             Set CylinderFace = entity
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
1506     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1511     Set assemblyDoc = doc
1512     On Error GoTo Failed
1513     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1515     Set doc = component.GetModelDoc2()
1516     Require doc, "Component model is not loaded"
1517     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1518     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1520     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1521     Require ComponentCylinderGeom, "Component entity mapping failed"
1522     Exit Function
Failed:
1524     message = "(line " & CStr(Erl) & "): " & Err.Description
1525     Set doc = assemblyDoc
1526     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1535     box = component.GetBox(False, False)
1536     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1537     If nx <> 0 Then
1538         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1540         index = 1: sign = ny: plane = py
    Else
1542         index = 2: sign = nz: plane = pz
    End If
1544     a = sign * (box(index) - plane)
1545     b = sign * (box(index + 3) - plane)
1546     low = a: high = b
1547     If b < a Then
1548         low = b: high = a
    End If
1550     centre = (low + high) / 2
1551     If wantOutside Then
1552         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1554         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1556     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1563     Set surface = entity.GetSurface()
1564     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1566     params = surface.CylinderParams
1567     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1568     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1573     For Each item In values
1574         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1580     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1582     For Each key In components.Keys
1583         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1585         map(CStr(key)) = CStr(component.Name2)
    Next key
1587     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1598     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1599         RecordMitigation "showconfiguration-already-active", False, True
1600         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1603     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1605     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1606     If nowActive = configName Then
1607         If Not shown Then
1608             RecordMitigation "showconfiguration-false-but-active", True, True
1609             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1611         Exit Sub
    End If
1613     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1622     Set configManager = doc.ConfigurationManager
1623     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1625     existing = doc.GetConfigurationNames()
1626     If Not IsEmpty(existing) Then
1627         For Each item In existing
1628             If Len(names) > 0 Then names = names & ", "
1629             names = names & CStr(item)
1630             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1634     Set config = configManager.ActiveConfiguration
1635     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1637     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1640     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1641     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1643     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1645     If config.Name <> configName Then
1646         RecordMitigation "configuration-activate-after-add", True, True
1647         ActivateConfiguration doc, configName, "the new configuration"
1648         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1650     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1653         instance = CStr(components(CStr(item)).Name2)
1654         statuses = ""
1655         For attempt = 0 To 1
1656             If attempt = 1 Then
1657                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1659                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1662             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1664             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1665             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1666             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1668             status = component.SetSuppression2(0)
1669             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1670             If status = swSuppressionChangeOk Then
1671                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1672                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1673                 Exit For
            End If
        Next attempt
1676         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1678     wanted = master
1679     If requestedActive <> "master" Then wanted = configName
1680     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1682     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1684     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1685     Set entry = CreateObject("Scripting.Dictionary")
1686     entry("kind") = "configuration"
1687     entry("master") = master
1688     entry("name") = configName
1689     entry("active") = wanted
1690     entry("targets") = targets
1691     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1693     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1701     Set configManager = doc.ConfigurationManager
1702     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1704     Set config = configManager.ActiveConfiguration
1705     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1707     states = config.GetDisplayStates()
1708     If Not IsEmpty(states) Then
1709         For Each item In states
1710             If Len(names) > 0 Then names = names & ", "
1711             names = names & CStr(item)
1712             defaultState = CStr(item)
1713             count = count + 1
        Next item
    End If
1716     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1717     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1719     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1721     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1722     For Each item In targets
1723         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1725         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1727         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1729             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1731             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1733             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1734             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1737     wanted = defaultState
1738     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1740     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1741     Set entry = CreateObject("Scripting.Dictionary")
1742     entry("kind") = "display_state"
1743     entry("default") = defaultState
1744     entry("name") = stateName
1745     entry("active") = wanted
1746     entry("targets") = targets
1747     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1749     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1754     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1756     everyComponent = AssemblyDocument(model).GetComponents(True)
1757     If Not IsEmpty(everyComponent) Then
1758         For Each item In everyComponent
1759             Set component = item
    stepLabel = currentIdentity & ": Name2"
1761             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1764     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1772     existing = model.GetConfigurationNames()
1773     For Each item In existing
1774         If Len(names) > 0 Then names = names & ", "
1775         names = names & CStr(item)
1776         count = count + 1
1777         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1779     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1781     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1783     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1785     active = config.Name
1786     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1787     Set instanceMap = entry("components")
1788     For Each item In existing
1789         ActivateConfiguration model, CStr(item), "saved configuration"
1790         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1792         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1794             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1795             Set component = parts(CStr(instanceMap(label)))
1796             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1798             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1801     ActivateConfiguration model, active, "saved configuration (reactivating)"
1802     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1807     Set parts = SavedComponents(model)
1808     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1810     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1812         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1813         Set component = parts(CStr(instanceMap(label)))
1814         expected = swComponentVisible
1815         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1817         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1825     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1827     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1829     states = config.GetDisplayStates()
1830     For Each item In states
1831         If Len(names) > 0 Then names = names & ", "
1832         names = names & CStr(item)
1833         count = count + 1
1834         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1836     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1838     CheckVisibility model, entry, CStr(entry("active"))
1839     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1841         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1842         CheckVisibility model, entry, CStr(item)
    Next item
1844     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1851     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1852     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1853     Require model, "The saved assembly could not be reopened to read its states back"
1854     On Error GoTo Failed
1855     For Each entry In stateChecks
1856         If Len(report) > 0 Then report = report & "; "
1857         If CStr(entry("kind")) = "configuration" Then
1858             report = report & ReadBackConfiguration(model, entry)
        Else
1860             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1864     app.CloseDoc model.GetTitle()
1865     CheckSavedStates = "saved file read back: " & report
1866     Exit Function
Failed:
1868     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1870     app.CloseDoc model.GetTitle()
1871     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1876     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1878     Set feature = doc.FirstFeature()
1879     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1881         If feature.GetTypeName2() = "RefPlane" Then
1882             If count = wanted Then Exit Do
1883             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1886         Set feature = feature.GetNextFeature()
    Loop
1888     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1890     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1892     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1893     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1895         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1896         Require feature, "Reference plane failed"
1897         Set feature = NewestFeature()
    End If
1899     Require feature, "Reference plane failed"
1900     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1908     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1910     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1911     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1913     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1915     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1917     doc.ClearSelection2 True
1918     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1920     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1921     Set WorldAxis = NewestFeature()
1922     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1928     Set vertex = edge.GetStartVertex()
1929     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1931     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1933     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1934     For i = 0 To 1
1935         Set vertex = vertices(i)
1936         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1938         point = vertex.GetPoint()
1939         If PointDistance(point, startPoint) <= 0.0000001 Then
1940             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1942             radii(i) = endRadius
        Else
1944             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1947     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1948     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1952     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1958     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1959     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1961     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1966     ReDim result(LBound(values) To UBound(values))
1967     For i = LBound(values) To UBound(values)
1968         result(i) = CDbl(values(i))
    Next i
1970     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1975     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1977     Set point = app.GetMathUtility().CreatePoint(coordinates)
1978     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1980     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1982     Set point = point.MultiplyTransform(sketchTransform)
1983     Require point, "Math point transform failed"
1984     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1987         values = point.ArrayData
1988         RecordMitigation "arraydata-copy-always"
1989         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1990             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1992             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1996         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2007     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2008     matrix = TransformValues(sketchTransform)
2009     If Not MatrixUsable(matrix) Then Exit Function
2010     localValues = MatrixPoint(matrix, x, y, z)
2011     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
2012     RecordMitigation "localpoint-arraydata-mismatch"
2013     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2016     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2025     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2026     If planar Then
2027         mapped = PlaneMap(x, y, z)
2028         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2029             RecoverLocalPoint = mapped
2030             Exit Function
        End If
    End If
2033     RecordMitigation "localpoint-zero-detected"
2034     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2035     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2036     If Not matrixLogged Then
2037         If IsArray(matrix) Then
2038             note = note & " matrix=" & NumberList(matrix)
        Else
2040             note = note & " matrix=unavailable"
        End If
2042         matrixLogged = True
    End If
2044     If MatrixUsable(matrix) Then
2045         localValues = MatrixPoint(matrix, x, y, z)
2046         If planar Then
2047             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2048                 RecordMitigation "localpoint-matrix-mismatch"
2049                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2050                 localValues = Empty
            End If
        End If
2053         If IsArray(localValues) Then
2054             RecordMitigation "localpoint-matrix"
2055             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2056             RecoverLocalPoint = localValues
2057             Exit Function
        End If
    End If
2060     If planar Then
2061         RecordMitigation "localpoint-planemap"
2062         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2063         RecoverLocalPoint = mapped
2064         Exit Function
    End If
2066     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2067     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2073     On Error GoTo Failed
2074     TransformValues = sketchTransform.ArrayData
2075     Exit Function
Failed:
2077     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2083     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2093     If Not IsArray(matrix) Then Exit Function
2094     first = LBound(matrix)
2095     If UBound(matrix) - first < 12 Then Exit Function
2096     For i = 0 To 12
2097         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2099     For i = 0 To 2
2100         For j = 0 To 2
2101             dot = 0#
2102             For k = 0 To 2
2103                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2105             expected = 0#
2106             If i = j Then expected = 1#
2107             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2110     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2116     first = LBound(matrix)
2117     scaleFactor = CDbl(matrix(first + 12))
2118     For j = 0 To 2
2119         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2121     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2126     For i = LBound(values) To UBound(values)
2127         If i > LBound(values) Then text = text & ","
2128         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2130     NumberList = text
End Function

Private Sub BeginEntity()
2134     If swMajor < 34 Then Exit Sub
2135     oldAddToDB = doc.SketchManager.AddToDB
2136     entityModeSaved = True
2137     doc.SketchManager.AddToDB = True
2138     RecordMitigation "addtodb-always"
2139     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2143     If Not entityModeSaved Then Exit Sub
2144     doc.SketchManager.AddToDB = oldAddToDB
2145     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2151     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2153     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2155     Set display = doc.AddDimension2(x, y, z)
2156     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2158     Set value = display.GetDimension2(0)
2159     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2161     value.SystemValue = size
2162     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2169     Set equations = doc.GetEquationMgr()
2170     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2172     index = equations.Add2(equations.GetCount(), text, True)
2173     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2179     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2181     text = """" & target.FullName & """ = " & rightSide
2182     AddEquation text
2183     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2184     Set drivenDimensions(drivenCount) = target
2185     drivenExpected(drivenCount) = expected
2186     drivenLabels(drivenCount) = label & ": " & text
2187     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2192     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2194         measured = drivenDimensions(i).SystemValue
2195         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2203     Set feature = doc.FeatureByPositionReverse(0)
2204     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2206         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2208     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2214     Set feature = doc.FirstFeature()
2215     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2217         If feature.GetTypeName2() = wanted Then
2218             Set FindFeature = feature
2219             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2222         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2228     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2229     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2235     bodies = SolidBodies()
2236     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2238         properties = body.GetMassProperties(1#)
2239         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2241     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2247     bodies = SolidBodies()
2248     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2250         properties = body.GetMassProperties(1#)
2251         total = total + CDbl(properties(LBound(properties) + 3))
2252         For i = 0 To 2
2253             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2256     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2257     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2264     direction(axisIndex) = side
2265     bodies = SolidBodies()
2266     first = True
2267     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2269         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2270         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2275         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2276         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2282     measured = MeasuredVolume()
2283     tolerance = 0.0001 * Abs(expected)
2284     If tolerance < 0.05 Then tolerance = 0.05
2285     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2286     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2291     measured = MeasuredExtreme(axisIndex, side)
2292     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2293     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2294     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2299     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2300     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2301     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2306     Set feature = FindFeature("SheetMetal")
2307     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2309     Set sheetData = feature.GetDefinition()
2310     Require sheetData, "Sheet-Metal feature data unavailable"
2311     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2316             Set allowance = sheetData.GetCustomBendAllowance()
2317             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2319             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2321             measured = allowance.KFactor
    End Select
2323     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2324     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2328     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2329     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2335     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2337         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2338         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2340         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2342         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2345     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2347     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2348     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2358     baseRoute = ""
2359     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2360     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2361     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2363     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2364     If Not feature Is Nothing Then
2365         baseRoute = "insert"
2366         Set BaseFlangeFeature = feature
2367         Exit Function
    End If
2369     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2373     RecordMitigation "baseflange-doc-example", True, True
2374     PrepareBaseFlange profileFeature, kFactor, False
2375     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2377     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2378     If Not feature Is Nothing Then
2379         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2381         Set sheet = FindFeature("SheetMetal")
2382         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2384         Set sheetData = sheet.GetDefinition()
2385         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2387         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2389         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2391         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2393         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2395         sheetData.ReleaseSelectionAccess
2396         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2397         baseRoute = "insert"
2398         Set BaseFlangeFeature = feature
2399         Exit Function
    End If
2401     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2403     RecordMitigation "baseflange-featuredata", True, True
2404     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2405     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2407     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2408     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2410     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2412     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2415     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2417         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2419         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2422         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2425     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2427     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2429     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2431     Set feature = doc.FeatureManager.CreateFeature(baseData)
2432     If Not feature Is Nothing Then
2433         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2434         baseRoute = "featuredata"
2435         Set BaseFlangeFeature = feature
2436         Exit Function
    End If
2438     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2439     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2445     Set flange = FindFeature("SMBaseFlange")
2446     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2448     Set baseFlangeData = flange.GetDefinition()
2449     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2451     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2452     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2454         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2456         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2459         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2461         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2464     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2466     baseFlangeData.ReleaseSelectionAccess
2467     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2468     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2473     near = MeasuredExtreme(axisIndex, -side)
2474     far = MeasuredExtreme(axisIndex, side)
2475     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2476         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2478         BaseFlangeSide = "wrong"
    Else
2480         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2485     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2490     doc.EditUndo2 1
2491     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2500     Set profileFeature = lastFeature
2501     Require profileFeature, "Base flange profileFeature sketch missing"
2502     origin = planeOffset * 1000#
2503     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2505     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2506     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2507     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2508     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2510         RecordMitigation "baseflange-thicken-reverse", True, True
2511         BaseFlangeUndo
2512         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2513         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2514         If verdict = "ok" Then
2515             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2517             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2520             RecordMitigation "baseflange-reverse-direction", True, True
2521             BaseFlangeUndo
2522             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2523             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2524             If verdict = "ok" Then
2525                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2527                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2530                 RecordMitigation "baseflange-modify-reverse", True, True
2531                 BaseFlangeUndo
2532                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2533                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2534                 For Each member In Array("ReverseThickness", "ReverseDirection")
2535                     If verdict = "ok" Then Exit For
2536                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2537                     FlipBuiltBaseFlange CStr(member), tried
2538                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2539                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2540                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2541                         FlipBuiltBaseFlange CStr(member), tried
2542                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2545                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2546                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2550     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2551     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2560     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2562     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2563     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2567     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2569     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2571     Set profileSketch = doc.SketchManager.ActiveSketch
2572     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2574     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2575     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2576     If IsArray(spanStart) Then
2577         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2578         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2579         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2583         doc.ClearSelection2 True
2584         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2586         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2588         segments = profileSketch.GetSketchSegments()
2589         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2590         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2592         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2594         Set endPoint = profileLine.GetEndPoint2()
2595         Require startPoint, "Converted flange edge has no start point"
2596         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2598         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2600         pb = Array(endPoint.X, endPoint.Y, 0#)
2601         count = 4
    End If
2603     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2604     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2605     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2606     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2607     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2608     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2609     For i = 0 To count - 2
2610         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2611         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2613         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2614         EndEntity
2615         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2618     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2620     doc.SketchManager.InsertSketch True
2621     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2625     Set flangeEdges(0) = edge
2626     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2627     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2635     ReDim edges(count - 1)
2636     ReDim sketches(count - 1)
2637     For i = 0 To count - 1
2638         Set edges(i) = flangeEdges(i)
2639         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2642     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2643     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2644     edgeList = edges
2645     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2647     result = flangeData.AddEdges(edgeList, sketchList)
2648     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2650     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2652     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2654     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2656     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2658     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2660     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2662     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2664     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2666     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2668     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2669     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2671         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2673         flangeData.UseReliefRatio = (reliefMode = 1)
2674         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2676             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2679             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2681             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2685     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2686     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2688     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2689     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2691     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2692     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2693         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2695     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2701     If reliefType = swCornerCircularRelief Then
2702         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2704         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2706         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2708         kept = cornerItem.SlotLength
    Else
2710         Exit Sub
    End If
2712     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2719     lengthMode = probeCandidate
2720     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2721     MultiEdgeLength = height
2722     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2723     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2724     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2734     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2736     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2738     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2739     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2741     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2743     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2744     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2748         RecordMitigation "corner-relief-body-scope", True, True
2749         bodyList = SolidBodies()
2750         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2751         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2753         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2755         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2756         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2757         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2758         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2760         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2761         If reliefError = swCornerReliefError_InvalidBody Then
2762             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2764             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2765             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2767             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2769         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2771     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2772     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2773     For index = LBound(corners) To UBound(corners)
2774         Set cornerItem = corners(index)
2775         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2777             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2779             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2781             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2786     For index = LBound(corners) To UBound(corners)
2787         Set cornerItem = corners(index)
2788         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2791     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2792     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2793     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2803     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2805     b = edge.GetEndVertex().GetPoint()
2806     length = PointDistance(a, b)
2807     If kind = "width" Then
2808         If PointDistance(corner, b) < 0.000000001 Then
2809             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2811             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2813         startAt = firstValue: endAt = firstValue + secondValue
    Else
2815         k = 0
2816         For i = 1 To 2
2817             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2819         If b(k) < a(k) Then
2820             swap = a: a = b: b = swap
        End If
2822         startAt = firstValue: endAt = length - secondValue
    End If
2824     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2825     For i = 0 To 2
2826         unit(i) = (b(i) - a(i)) / length
2827         startPoint(i) = a(i) + unit(i) * startAt
2828         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2830     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2837     first = LBound(matrix)
2838     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2839     length = Sqr(du * du + dv * dv)
2840     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2841     nu = -dv / length: nv = du / length
2842     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2843     If component * side < 0 Then
2844         nu = -nu: nv = -nv: component = -component
    End If
2846     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2847     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2858     candidate = probeCandidate
2859     If Len(candidate) = 0 Then candidate = "reverse-false"
2860     reverseSide = (Right$(candidate, 12) = "reverse-true")
2861     before = MeasuredExtreme(hemAxis, 1)
2862     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2863     target(0) = x: target(1) = y: target(2) = z
2864     If Left$(candidate, 15) = "edge-other-face" Then
2865         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2868     doc.ClearSelection2 True
2869     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2870     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2872     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2873     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2875     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2876     after = MeasuredExtreme(hemAxis, 1)
2877     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2878     added = volumeAfter - volumeBefore
2879     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2880     If added < 0.001 Then
2881         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2882         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2884     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2885     middle = before - thickness * 1000# / 2#
2886     delta = centroid - middle
2887     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2888     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2889     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2890     probeNote = noteText
2891     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2896     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2897     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2898         RecordMitigation "hem-edge-at-flange-top", False, True
2899         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2904     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2914     matrix = view.ModelToViewTransform.ArrayData
2915     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2916     first = LBound(matrix)
2917     For i = 0 To 5
2918         ones = 0
2919         zeros = 0
2920         For j = 0 To 2
2921             If i < 3 Then
2922                 value = CDbl(matrix(first + 3 * i + j))
            Else
2924                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2926             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2927             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2929         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2931     For i = 0 To 2
2932         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2939     first = LBound(matrix)
2940     For j = 0 To 2
2941         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2943     For i = 0 To 2
2944         For j = 0 To 2
2945             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2948     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2952     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2960     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2965     For i = 0 To 2
2966         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2968     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2974     stored = record(key)
2975     If convert = 0 Then
2976         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2978         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2989     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2991     matrix = view.ModelToViewTransform.ArrayData
2992     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2994     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2995     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2996     Set found = New Collection
2997     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2999         Set curve = entity.GetCurve()
3000         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3002             If curve.IsLine() Then
3003                 Set record = CreateObject("Scripting.Dictionary")
3004                 record("kind") = "line"
3005                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3007                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3009                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3011                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3014                 parameters = curve.CircleParams
3015                 Set record = CreateObject("Scripting.Dictionary")
3016                 record("kind") = "circle"
3017                 Set record("entity") = entity
3018                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3020                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3025     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3026     chosen = -1
3027     For convert = 0 To 1
3028         ok = True
3029         For Each record In found
3030             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3031             If record("kind") = "line" Then
3032                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3035         If ok Then
3036             chosen = convert
3037             Exit For
        End If
    Next convert
3040     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3041     spaceName = IIf(chosen = 0, "model", "view")
3042     For Each record In found
3043         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3044         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3046     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3052     For Each record In records
3053         If record("kind") = "line" Then
3054             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3055                 Set PlanSingle = record
3056                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3065     For Each record In records
3066         If record("kind") = "circle" Then
3067             If NearFlat(record("a"), point) Then
3068                 Set PlanReference = record
3069                 Exit Function
            End If
        End If
    Next record
3073     For Each record In records
3074         If record("kind") = "line" Then
3075             a = record("a")
3076             b = record("b")
3077             runX = b(0) - a(0)
3078             runY = b(1) - a(1)
3079             size = Sqr(runX * runX + runY * runY)
3080             If size > 0.000000001 Then
3081                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3082                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3083                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3084                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3085                         Set PlanReference = record
3086                         Exit Function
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
3098     dx = second(0) - first(0)
3099     dy = second(1) - first(1)
3100     length = Sqr(dx * dx + dy * dy)
3101     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3102     Set lineRecord = PlanSingle(records, first, second)
3103     If Not lineRecord Is Nothing Then
3104         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3106         DimensionPlan.Add lineRecord
3107         Exit Function
    End If
3109     Set one = PlanReference(records, first, dx / length, dy / length)
3110     Set two = PlanReference(records, second, dx / length, dy / length)
3111     If one Is Nothing Or two Is Nothing Then Exit Function
3112     If one Is two Then Exit Function
3113     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3115     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3117     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3121     On Error GoTo Failed
3122     Pick entity, appendSelection, 0
3123     TryPick = True
3124     Exit Function
Failed:
3126     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3133     doc.ClearSelection2 True
3134     If source Is Nothing Then
3135         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3137         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3140         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3142         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3144         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3146     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3148     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3150     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3151         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3153         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3155         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3157         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3158         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3160     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3166     For Each record In plan
3167         If Len(kinds) > 0 Then kinds = kinds & "+"
3168         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3171     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3173     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3175     doc.ClearSelection2 True
3176     Set pickView = view
3177     i = 0
3178     For Each record In plan
3179         If Not TryPick(record("entity"), i > 0) Then
3180             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3182             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3183             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3185         i = i + 1
    Next record
3187     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3189     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3191     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3193     Set display = doc.AddDimension2(textX, textY, 0#)
3194     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3196     Set dimensionValue = display.GetDimension2(0)
3197     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3199     measured = dimensionValue.SystemValue / 0.001
3200     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3202     doc.ClearSelection2 True
3203     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3209     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3211     Set view = drawingInterface.GetFirstView()
3212     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3214         Set display = view.GetFirstDisplayDimension5()
3215         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3217             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3218             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3220             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3222             If seen.Exists(key) Then
3223                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3226                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3229             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3232         Set view = view.GetNextView()
    Loop
3234     For i = LBound(expected) To UBound(expected)
3235         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3237         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3238         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3240             seen.Remove key
        Else
3242             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3246     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3247     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3258     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3260     Set sheetObject = drawingInterface.GetCurrentSheet()
3261     Require sheetObject, "The new drawing has no current sheet"
3262     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3264     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3265     labels = Array("base", "vertical", "beside")
3266     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3267     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3268     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3269     For k = 0 To 2
3270         Set activeView = views(k)
3271         axes(k) = ViewDrop(activeView)
3272         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3274         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3276     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3277     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3278     ReDim expected(UBound(dims))
3279     For index = 0 To UBound(dims)
3280         dimensionItem = dims(index)
3281         expected(index) = CDbl(dimensionItem(0))
3282         chosenView = -1
3283         For k = 0 To 2
3284             If Not cacheDone(k) Then
3285                 Set activeView = views(k)
3286                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3287                 cacheDone(k) = True
            End If
3289             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3290             If Not plan Is Nothing Then
3291                 chosenView = k
3292                 Exit For
            End If
        Next k
3295         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3296         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3298         outline = activeView.GetOutline()
3299         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3300         text = ""
    stepLabel = currentIdentity & ": Count"
3302         For k = 0 To plan.Count - 1
3303             If k > 0 Then text = text & " + "
3304             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3307         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3309     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3316     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3318     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3319     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3321     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3322     If Err.Number = 0 Then SaveFile path
3323     failureNumber = Err.Number
3324     failure = Err.Description
3325     failingStep = stepLabel
3326     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3328     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3329     stepLabel = failingStep
3330     On Error GoTo 0
3331     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3332     stepLabel = currentIdentity & ": DXF file check"
3333     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3335     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3337     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3339     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3344     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3345     Set BreakCornerFeature = NewestFeature()
3346     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3348     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3354     Set FoldedFlatPattern = FindFeature("FlatPattern")
3355     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3357     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3358     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3359     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3371     along = distance: across = distance * Tan(angle)
3372     If wantFlipped Then
3373         wanted = across: other = along
    Else
3375         wanted = along: other = across
    End If
3377     flipBit = wantFlipped
3378     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3380         doc.ClearSelection2 True
3381         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3382         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3384         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3385         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3386         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3388         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3389         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3390         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3391         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3392         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3394         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3396         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3398         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3399         flipBit = Not flipBit
    Next attempt
3401     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3402     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3409     RecordMitigation "fillet3-variable-doc-example", True, True
3410     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3412     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3414         doc.ClearSelection2 True
3415         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3418     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3419     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3430     RecordMitigation "fillet-variable-featuredata", True, True
3431     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3432     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3433     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3437     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3438     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3440     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3441     Set edgeArray(0) = edge
3442     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3444     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3446     count = filletData.FilletItemsCount
3447     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3449         RecordMitigation "fillet-variable-access-selections", True, True
3450         firstCount = count
3451         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3452         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3454         accessed = filletData.AccessSelections(doc, Nothing)
3455         failureNumber = Err.Number
3456         failure = Err.Description
3457         Err.Clear
3458         On Error GoTo 0
3459         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3463             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3464             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3466         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3468         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3470         count = filletData.FilletItemsCount
3471         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3473             If accessed Then filletData.ReleaseSelectionAccess
3474             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3476         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3479     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3481     Set ends(1) = edge.GetEndVertex()
3482     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3484         Set filletItem = filletData.GetFilletItemAtIndex(index)
3485         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3486         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3488         point = filletItem.GetPoint()
3489         failure = Err.Description
3490         If Err.Number <> 0 Then point = Empty
3491         Err.Clear
3492         On Error GoTo 0
3493         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3494         matched = -1
3495         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3497             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3499         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3500         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3501         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3503         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3506     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3508     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3509     If VariableFilletFeatureData Is Nothing Then
3510         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3512         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3518     IsFilletCandidate = (itemName = "fillet3-edge-vertices-mark1" Or itemName = "featurefillet-edge-vertices-mark1" Or itemName = "fillet3-edge-vertices-mark0" Or itemName = "modeldoc-fillet3-edge-vertices-mark1")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3523     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3524     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3530     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3532     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3533     If Err.Number <> 0 Then
3534         Err.Clear
3535         SelectionDetail = "sel=?"
3536         Exit Function
    End If
3538     For i = 1 To total
3539         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3541         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3550         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3552         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3554     Err.Clear
3555     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3561     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3563     point = vertex.GetPoint()
3564     If Err.Number <> 0 Or Not IsArray(point) Then
3565         Err.Clear
3566         VertexText = "?"
3567         Exit Function
    End If
3569     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3575     ItemKind = "?"
3576     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3578     found = target.GetPoint()
3579     If Err.Number = 0 Then
3580         ItemKind = "V"
3581         Exit Function
    End If
3583     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3585     Set found = target.GetCurve()
3586     If Err.Number = 0 Then ItemKind = "E"
3587     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3593     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3595     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3596     If Err.Number <> 0 Or filletData Is Nothing Then
3597         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3598         Err.Clear
3599         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3602     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3604     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3606     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3608     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3609     Set edgeArray(0) = edge
3610     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3612     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3614     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3616     Set item = filletData.GetFilletItemAtIndex(0)
3617     If item Is Nothing Then
3618         text = text & " item0=none"
    Else
3620         text = text & " item0=" & ItemKind(item)
    End If
3622     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3623     Err.Clear
3624     FilletDataCounts = "items " & text
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 13 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): the edge and its two end vertices are selected, then
    ' one of four calls. No call edits existing feature data or builds a feature from data. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long, vertexMark As Long, i As Long
    Dim startRadius As Double, endRadius As Double, chosen As String, beforeName As String, returnedCount As Variant, returnText As String
3632     chosen = probeCandidate
3633     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3634     options = 1 Or 64 Or 128 Or straight
3635     vertexMark = 1
3636     If chosen = "fillet3-edge-vertices-mark0" Then vertexMark = 0
3637     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3638     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3640     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3642     Set vertices(1) = edge.GetEndVertex()
3643     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3644     If chosen = "fillet3-edge-vertices-mark1" Then NoteAdd FilletDataCounts(edge)
3645     Pick edge, False, 1
3646     NoteAdd "after edge " & SelectionDetail()
3647     For i = 0 To 1
3648         Pick vertices(i), True, vertexMark
    Next i
3650     NoteAdd "before call " & SelectionDetail()
3651     beforeName = NewestName()
3652     returnText = "none"
3653     Select Case chosen
        Case "fillet3-edge-vertices-mark1", "fillet3-edge-vertices-mark0"
    stepLabel = currentIdentity & ": FeatureFillet3"
3656             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Case "featurefillet-edge-vertices-mark1"
    stepLabel = currentIdentity & ": FeatureFillet"
3659             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        Case "modeldoc-fillet3-edge-vertices-mark1"
            ' IModelDoc2.FeatureFillet3(R1, Propagate, Ftyp, VarRadTyp, OverflowType, NRadii, Radii, UseHelpPoint, UseTangentHoldLine) -> Long.
    stepLabel = currentIdentity & ": FeatureFillet3"
3663             returnedCount = doc.FeatureFillet3(startRadius, True, 1, (straight <> 0), 0, 2, radii, False, False)
3664             returnText = CStr(returnedCount)
        Case Else
3666             Err.Raise 5, , "Unknown variable fillet candidate " & chosen
    End Select
3668     If Not feature Is Nothing Then returnText = "feature"
3669     NoteAdd "ret=" & returnText
3670     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3672         Set newest = NewestFeature()
3673         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3675             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3677                 NoteAdd "newest=" & newest.Name
3678                 Set feature = newest
            End If
        End If
    End If
3682     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3686     If value Then
3687         YesNo = "True"
    Else
3689         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3698     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3700     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3702     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3703     If selected Or after = before + 1 Then
3704         If Not selected Then
3705             RecordMitigation "feature-select2-false-but-selected", True, True
3706             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3708         Exit Sub
    End If
3710     If Len(byNameType) > 0 Then
3711         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3713         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3715         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3716             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3717             Exit Sub
        End If
    End If
3720     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3726     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3727     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3729         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3731         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3733         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3734         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3735         If grew = 1 Then
3736             If i > 0 Then
3737                 RecordMitigation "start-point-select-type", True, True
3738                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3740             SelectStartPoint = CStr(kinds(i))
3741             Exit Function
        End If
    Next i
3744     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3750     If candidate Is Nothing Then
3751         Set made = NewestFeature()
    Else
3753         Set made = candidate
    End If
3755     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3757     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3759     shown = made.Name
3760     For Each piece In Split(LCase$(wanted), "|")
3761         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3763     If shown = beforeName Or Not found Then
3764         stepLabel = currentIdentity & ": " & apiName
3765         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3767     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3772     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3774     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3778     If returned Then Exit Sub
3779     RecordMitigation "variable-helix-call-returned-false", False, True
3780     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3788     Set helixData = helix.GetDefinition()
3789     If helixData Is Nothing Then
3790         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3791         Exit Sub
    End If
3793     pitchCount = "n/a"
3794     If wantVariable Then
3795         pitchCount = "unreadable"
3796         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3798         pitchCount = CStr(helixData.PitchCount)
3799         If Err.Number <> 0 Then pitchCount = "unreadable"
3800         Err.Clear
3801         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3804     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3806     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3811     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3812     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3814         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3816     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3818         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3820     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3822         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3824     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3825     If wantVariable And IsNumeric(pitchCount) Then
3826         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3828     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3835     doc.ClearSelection2 True
3836     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3837     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3839     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3840     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3841     HelixReadBack made, expected, label, False, 0
3842     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
3851     chosen = probeCandidate
3852     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
3853     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
3855     doc.ClearSelection2 True
3856     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3858         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3860         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
3862         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3864     beforeName = NewestName()
3865     probeNote = ""
3866     NoteAdd chosen & ": Helixdef " & CStr(defined)
3867     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
3868     If Len(returns) > 0 Then returns = returns & " "
3869     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
3870     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
3872         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
3874         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
3876     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3877         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3878         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
3880     NoteAdd returns
3881     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
3882     editing = "?"
3883     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3885     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
3886     Err.Clear
3887     On Error GoTo 0
3888     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3890     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3891     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
3892     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3893     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3894     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
3899     If failed Then
3900         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
3902         HelixReturnText = "-"
    ElseIf CBool(returned) Then
3904         HelixReturnText = "T"
    Else
3906         HelixReturnText = "F"
3907         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
3913     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3915     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
3916     failed = (Err.Number <> 0)
3917     Err.Clear
3918     On Error GoTo 0
3919     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
3924     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3926     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
3927     failed = (Err.Number <> 0)
3928     Err.Clear
3929     On Error GoTo 0
3930     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
3935     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3937     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
3938     failed = (Err.Number <> 0)
3939     Err.Clear
3940     On Error GoTo 0
3941     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
3946     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
3948     returned = doc.ForceRebuild3(True)
3949     failed = (Err.Number <> 0)
3950     Err.Clear
3951     On Error GoTo 0
3952     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3957     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3966     Set reference = curveFeature.GetSpecificFeature2()
3967     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3969     Set firstEdge = reference.GetFirstSegment()
3970     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3972     Set curveObject = firstEdge.GetCurve()
3973     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3975     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3977     values = curveObject.Evaluate2(startParameter, 1)
3978     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3979     first = LBound(values)
3980     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3981     For i = 0 To 2
3982         helixStart(i) = CDbl(values(first + i))
3983         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3985     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3986     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3987     For i = 0 To 2
3988         helixTangent(i) = helixTangent(i) / length
    Next i
3990     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3997     Set reference = curveFeature.GetSpecificFeature2()
3998     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4000     Set edge = reference.GetFirstSegment()
4001     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4002     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4004         count = reference.GetSegmentCount()
4005         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4007             Set edge = reference.GetNextSegment()
4008             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4011     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4018     helixEndKnown = False
4019     On Error GoTo Unavailable
4020     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4022     Set curveObject = lastEdge.GetCurve()
4023     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4025     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4027     values = curveObject.Evaluate2(endParameter, 1)
4028     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4029     first = LBound(values)
4030     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4031     For i = 0 To 2
4032         helixEnd(i) = CDbl(values(first + i))
4033         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4035     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4036     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4037     For i = 0 To 2
4038         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4040     helixEndKnown = True
4041     Exit Sub
Unavailable:
4043     helixEndKnown = False
4044     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4051     Set edge = CurveEdge(curveFeature, wantEnd)
4052     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4054         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4057         Set vertex = edge.GetStartVertex()
    End If
4059     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4061     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4063     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4065     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4067     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4069     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4070     If wantEnd Then
4071         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4073         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4081     If PlaneHas("path-by-name") Then
4082         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4084         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4087     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4088     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4090         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4092         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4093         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4096         Set reference = curveFeature.GetSpecificFeature2()
4097         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4099         count = reference.GetSegmentCount()
4100         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4102         Set edge = reference.GetFirstSegment()
4103         For i = 1 To count
4104             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4106             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4108             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4110             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4112             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4115         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4116         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4118         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4127     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4129         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4131     SelectSweepPath curveFeature
4132     If PlaneHas("circular-profile") Then
4133         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4135         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4138         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4139         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4141         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4143         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4145         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4147         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4149         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4151         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4154         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4156     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4157         DiagEndFaces
4158         NoteProbe
    End If
4160     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4166     baseName = itemName
4167     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4168     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4173     PlaneBase = ""
4174     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4175     PlaneBase = probeCandidate
4176     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4181     PlaneHas = False
4182     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4187     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4192     For i = LBound(values) To UBound(values)
4193         If i > LBound(values) Then text = text & ","
4194         text = text & NoteNumber(CDbl(values(i)))
    Next i
4196     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4202     first = LBound(matrix)
4203     scaleFactor = CDbl(matrix(first + 12))
4204     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4205     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4206     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4207     For i = 0 To 2
4208         For j = 0 To 2
4209             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4212     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4216     diagLengthKnown = False
4217     diagLength = 0#
4218     diagEdges = 0
4219     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4220     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4228     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4229     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4230     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4231     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4232     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4233     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4234     text = text & " pierce=" & diagPierceText
4235     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4242     diagLengthKnown = False
4243     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4245     Set reference = curveFeature.GetSpecificFeature2()
4246     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4248     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4250     Set edge = reference.GetFirstSegment()
4251     For i = 1 To edgeCount
4252         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4254         Set curve = edge.GetCurve()
4255         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4257         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4259         total = total + curve.GetLength3(lowParameter, highParameter)
4260         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4262         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4264     diagLength = total * 1000#
4265     diagEdges = edgeCount
4266     diagLengthKnown = True
4267     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4269     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4276     diagCentreText = ""
4277     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4279     Set centrePoint = circleSegment.GetCenterPoint2()
4280     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4282     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4284     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4286     sz = centrePoint.Z
4287     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4289     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4290     If Err.Number <> 0 Then GoTo Finish
4291     If Not MatrixUsable(matrix) Then GoTo Finish
4292     model = MatrixInversePoint(matrix, sx, sy, sz)
4293     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4294     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4296     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4302     diagFacesText = ""
4303     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4305     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4306     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4307     For i = LBound(bodies) To UBound(bodies)
4308         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4310         faces = body.GetFaces()
4311         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4312         For j = LBound(faces) To UBound(faces)
4313             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4315             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4317                 box = face.GetBox()
4318                 If Err.Number = 0 And IsArray(box) Then
4319                     first = LBound(box)
4320                     count = count + 1
4321                     If count <= 3 Then
4322                         If Len(text) > 0 Then text = text & ";"
4323                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4326                 Err.Clear
            End If
4328             Err.Clear
        Next j
    Next i
4331     diagFacesText = text
4332     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4334     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4339     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4346     doc.SketchManager.Insert3DSketch True
4347     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4348     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4350     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4351     EndEntity
4352     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4354     doc.SketchManager.Insert3DSketch True
4355     Set sketchFeature = NewestFeature()
4356     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4358     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4360     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4362     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4364     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4372     DiagReset
4373     CurveStart curveFeature
4374     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4375     note = ""
4376     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4377     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4379     CurveEnd curveFeature
4380     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4381     DiagCurveLength curveFeature
4382     chosen = PlaneBase()
4383     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4385     doc.ClearSelection2 True
4386     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4387     first = swRefPlaneReferenceConstraint_Perpendicular
4388     second = swRefPlaneReferenceConstraint_Coincident
4389     If chosen = "origin-on-curve" Then
4390         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4391         second = 0
4392         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4394         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4396         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4398         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4400     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4401     NoteProbe
4402     summary = SelectionSummary()
4403     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4405     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4406     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4407     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4412     If helixStartKnown Then
4413         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4415         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4423     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4425     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4426     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4427     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4428     first = LBound(matrix)
4429     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4430     If dotValue > 1# Then dotValue = 1#
4431     If dotValue < 0.000000000001 Then
4432         angle = 1.5707963267949
    Else
4434         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4436     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4438     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4439     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4440     NoteProbe
4441     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4444         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4445         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4446         If dotValue > 1# Then dotValue = 1#
4447         If dotValue < 0.000000000001 Then
4448             farAngle = 1.5707963267949
        Else
4450             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4452         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4454         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4455             RecordMitigation "profile-plane-through-curve-end", True, True
4456             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4457             For i = 0 To 2
4458                 helixStart(i) = helixEnd(i)
4459                 helixTangent(i) = helixEndTangent(i)
            Next i
4461             localValues = farValues
4462             angle = farAngle
4463             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4466     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4467     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4473     doc.ClearSelection2 True
4474     sketchPlane = "on_plane"
4475     Require planeFeature, "Profile plane was not built"
4476     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4478     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4480     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4485     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4486     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4487     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4494     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4496         diagPierceText = "off"
4497         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4498         Exit Sub
    End If
4500     diagPierceText = "on"
4501     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4503     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4505     Set centrePoint = circleSegment.GetCenterPoint2()
4506     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4508     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4510     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4512     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4514     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4516     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4517     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4519     doc.SketchAddConstraints "sgATPIERCE"
4520     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4521     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4523     doc.ClearSelection2 True
4524     Exit Sub
Skipped:
4526     reason = Err.Description
4527     On Error Resume Next
4528     RecordMitigation "pierce-relation-skipped", True, True
4529     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4530     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4532     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4536     Select Case index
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
4648     Select Case index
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
4760     Select Case index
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
4772     Select Case index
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
4884     checkFailures = ""
4885     checkReport = ""
4886     Select Case index
        Case 0
4888             ExpectVolume 6000.0#
4889             ExpectBound 0, -1, -10.0#
4890             ExpectBound 1, -1, -15.0#
4891             ExpectBound 2, -1, 0.0#
4892             ExpectBound 0, 1, 10.0#
4893             ExpectBound 1, 1, 15.0#
4894             ExpectBound 2, 1, 10.0#
        Case 1
4896             ExpectVolume 7200.0#
4897             ExpectBound 0, -1, -10.0#
4898             ExpectBound 1, -1, -15.0#
4899             ExpectBound 2, -1, 0.0#
4900             ExpectBound 0, 1, 10.0#
4901             ExpectBound 1, 1, 15.0#
4902             ExpectBound 2, 1, 12.0#
        Case 2
4904             ExpectVolume 62831.85#
4905             ExpectBound 0, -1, -30.0#
4906             ExpectBound 1, -1, -30.0#
4907             ExpectBound 2, -1, 0.0#
4908             ExpectBound 0, 1, 30.0#
4909             ExpectBound 1, 1, 30.0#
4910             ExpectBound 2, 1, 40.0#
        Case 3
4912             ExpectVolume 47123.89#
4913             ExpectBound 2, -1, 0.0#
4914             ExpectBound 2, 1, 40.0#
        Case 4
4916             ExpectVolume 5803.65#
4917             ExpectBound 0, -1, -10.0#
4918             ExpectBound 1, -1, -15.0#
4919             ExpectBound 2, -1, 0.0#
4920             ExpectBound 0, 1, 10.0#
4921             ExpectBound 1, 1, 15.0#
4922             ExpectBound 2, 1, 10.0#
        Case 5
4924             ExpectVolume 5671.7#
4925             ExpectBound 0, -1, -10.0#
4926             ExpectBound 1, -1, -15.0#
4927             ExpectBound 2, -1, 0.0#
4928             ExpectBound 0, 1, 10.0#
4929             ExpectBound 1, 1, 15.0#
4930             ExpectBound 2, 1, 10.0#
        Case 6
4932             ExpectVolume 5991.42#
4933             ExpectBound 0, -1, -10.0#
4934             ExpectBound 1, -1, -15.0#
4935             ExpectBound 2, -1, 0.0#
4936             ExpectBound 0, 1, 10.0#
4937             ExpectBound 1, 1, 15.0#
4938             ExpectBound 2, 1, 10.0#
        Case 7
4940             ExpectVolume 5980.69#
4941             ExpectBound 0, -1, -10.0#
4942             ExpectBound 1, -1, -15.0#
4943             ExpectBound 2, -1, 0.0#
4944             ExpectBound 0, 1, 10.0#
4945             ExpectBound 1, 1, 15.0#
4946             ExpectBound 2, 1, 10.0#
        Case 8
4948             ExpectVolume 5982.83#
4949             ExpectBound 0, -1, -10.0#
4950             ExpectBound 1, -1, -15.0#
4951             ExpectBound 2, -1, 0.0#
4952             ExpectBound 0, 1, 10.0#
4953             ExpectBound 1, 1, 15.0#
4954             ExpectBound 2, 1, 10.0#
        Case 9
4956             ExpectBound 0, -1, -10.0#
4957             ExpectBound 1, -1, -15.0#
4958             ExpectBound 2, -1, 0.0#
4959             ExpectBound 0, 1, 10.0#
4960             ExpectBound 1, 1, 15.0#
4961             ExpectBound 2, 1, 10.0#
        Case 10
4963             ExpectBound 0, -1, -10.0#
4964             ExpectBound 1, -1, -15.0#
4965             ExpectBound 2, -1, 0.0#
4966             ExpectBound 0, 1, 10.0#
4967             ExpectBound 1, 1, 15.0#
4968             ExpectBound 2, 1, 10.0#
        Case 11
4970             ExpectVolume 5990.0#
4971             ExpectBound 0, -1, -10.0#
4972             ExpectBound 1, -1, -15.0#
4973             ExpectBound 2, -1, 0.0#
4974             ExpectBound 0, 1, 10.0#
4975             ExpectBound 1, 1, 15.0#
4976             ExpectBound 2, 1, 10.0#
        Case 12
4978             ExpectVolume 5977.5#
4979             ExpectBound 0, -1, -10.0#
4980             ExpectBound 1, -1, -15.0#
4981             ExpectBound 2, -1, 0.0#
4982             ExpectBound 0, 1, 10.0#
4983             ExpectBound 1, 1, 15.0#
4984             ExpectBound 2, 1, 10.0#
        Case 13
4986             ExpectVolume 5980.0#
4987             ExpectBound 0, -1, -10.0#
4988             ExpectBound 1, -1, -15.0#
4989             ExpectBound 2, -1, 0.0#
4990             ExpectBound 0, 1, 10.0#
4991             ExpectBound 1, 1, 15.0#
4992             ExpectBound 2, 1, 10.0#
        Case 14
4994             ExpectVolume 5980.0#
4995             ExpectBound 0, -1, -10.0#
4996             ExpectBound 1, -1, -15.0#
4997             ExpectBound 2, -1, 0.0#
4998             ExpectBound 0, 1, 10.0#
4999             ExpectBound 1, 1, 15.0#
5000             ExpectBound 2, 1, 10.0#
        Case 15
5002             ExpectVolume 5976.91#
5003             ExpectBound 0, -1, -10.0#
5004             ExpectBound 1, -1, -15.0#
5005             ExpectBound 2, -1, 0.0#
5006             ExpectBound 0, 1, 10.0#
5007             ExpectBound 1, 1, 15.0#
5008             ExpectBound 2, 1, 10.0#
        Case 16
5010             ExpectVolume 5976.91#
5011             ExpectBound 0, -1, -10.0#
5012             ExpectBound 1, -1, -15.0#
5013             ExpectBound 2, -1, 0.0#
5014             ExpectBound 0, 1, 10.0#
5015             ExpectBound 1, 1, 15.0#
5016             ExpectBound 2, 1, 10.0#
        Case 17
5018             ExpectVolume 2098.5#
5019             ExpectBound 0, -1, -10.0#
5020             ExpectBound 1, -1, -15.0#
5021             ExpectBound 2, -1, 0.0#
5022             ExpectBound 0, 1, 10.0#
5023             ExpectBound 1, 1, 15.0#
5024             ExpectBound 2, 1, 10.0#
        Case 18
5026             ExpectVolume 2672.0#
5027             ExpectBound 0, -1, -10.0#
5028             ExpectBound 1, -1, -15.0#
5029             ExpectBound 2, -1, 0.0#
5030             ExpectBound 0, 1, 10.0#
5031             ExpectBound 1, 1, 15.0#
5032             ExpectBound 2, 1, 10.0#
        Case 19
5034             ExpectVolume 11623.01#
5035             ExpectBound 0, -1, 0.0#
5036             ExpectBound 1, -1, 0.0#
5037             ExpectBound 2, -1, 0.0#
5038             ExpectBound 0, 1, 60.0#
5039             ExpectBound 1, 1, 40.0#
5040             ExpectBound 2, 1, 5.0#
        Case 20
5042             ExpectVolume 11497.35#
5043             ExpectBound 0, -1, 0.0#
5044             ExpectBound 1, -1, 0.0#
5045             ExpectBound 2, -1, 0.0#
5046             ExpectBound 0, 1, 60.0#
5047             ExpectBound 1, 1, 40.0#
5048             ExpectBound 2, 1, 5.0#
        Case 21
5050             ExpectVolume 13288.94#
5051             ExpectBound 0, -1, -30.0#
5052             ExpectBound 1, -1, -30.0#
5053             ExpectBound 2, -1, 0.0#
5054             ExpectBound 0, 1, 30.0#
5055             ExpectBound 1, 1, 30.0#
5056             ExpectBound 2, 1, 5.0#
        Case 22
5058             ExpectVolume 13006.19#
5059             ExpectBound 0, -1, -30.0#
5060             ExpectBound 1, -1, -30.0#
5061             ExpectBound 2, -1, 0.0#
5062             ExpectBound 0, 1, 30.0#
5063             ExpectBound 1, 1, 30.0#
5064             ExpectBound 2, 1, 5.0#
        Case 23
5066             ExpectVolume 6250.0#
5067             ExpectBound 0, -1, -10.0#
5068             ExpectBound 1, -1, -20.0#
5069             ExpectBound 2, -1, 0.0#
5070             ExpectBound 0, 1, 10.0#
5071             ExpectBound 1, 1, 20.0#
5072             ExpectBound 2, 1, 10.0#
        Case 24
5074             ExpectVolume 6300.0#
5075             ExpectBound 0, -1, -10.0#
5076             ExpectBound 1, -1, -20.0#
5077             ExpectBound 2, -1, 0.0#
5078             ExpectBound 0, 1, 10.0#
5079             ExpectBound 1, 1, 20.0#
5080             ExpectBound 2, 1, 10.0#
        Case 25
5082             ExpectVolume 825.71#
        Case 26
5084             ExpectVolume 1290.17#
        Case 27
5086             ExpectBound 0, -1, -10.0#
5087             ExpectBound 1, -1, -10.0#
5088             ExpectBound 2, -1, 0.0#
5089             ExpectBound 0, 1, 10.0#
5090             ExpectBound 1, 1, 10.0#
5091             ExpectBound 2, 1, 30.0#
        Case 28
5093             ExpectBound 0, -1, -10.0#
5094             ExpectBound 1, -1, -10.0#
5095             ExpectBound 2, -1, 0.0#
5096             ExpectBound 0, 1, 10.0#
5097             ExpectBound 1, 1, 10.0#
5098             ExpectBound 2, 1, 40.0#
        Case 29
5100             ExpectVolume 6000.0#
5101             ExpectSize 0, 20.0#
5102             ExpectSize 1, 30.0#
5103             ExpectSize 2, 10.0#
        Case 30
5105             ExpectVolume 9375.0#
5106             ExpectSize 0, 25.0#
5107             ExpectSize 1, 30.0#
5108             ExpectSize 2, 12.5#
        Case 31
5110             ExpectVolume 392.7#
5111             ExpectBound 0, -1, -5.0#
5112             ExpectBound 1, -1, -5.0#
5113             ExpectBound 2, -1, 15.0#
5114             ExpectBound 0, 1, 5.0#
5115             ExpectBound 1, 1, 5.0#
5116             ExpectBound 2, 1, 20.0#
        Case 32
5118             ExpectVolume 392.7#
5119             ExpectBound 0, -1, -5.0#
5120             ExpectBound 1, -1, -5.0#
5121             ExpectBound 2, -1, 20.0#
5122             ExpectBound 0, 1, 5.0#
5123             ExpectBound 1, 1, 5.0#
5124             ExpectBound 2, 1, 25.0#
        Case 33
5126             ExpectVolume 299.43#
        Case 34
5128             ExpectVolume 318.09#
        Case 35
5130             ExpectVolume 6000.0#
5131             ExpectBound 0, -1, -10.0#
5132             ExpectBound 1, -1, -15.0#
5133             ExpectBound 2, -1, 0.0#
5134             ExpectBound 0, 1, 10.0#
5135             ExpectBound 1, 1, 15.0#
5136             ExpectBound 2, 1, 10.0#
        Case 36
5138             ExpectVolume 6000.0#
5139             ExpectBound 0, -1, -10.0#
5140             ExpectBound 1, -1, -15.0#
5141             ExpectBound 2, -1, 0.0#
5142             ExpectBound 0, 1, 10.0#
5143             ExpectBound 1, 1, 15.0#
5144             ExpectBound 2, 1, 10.0#
        Case 37
5146             ExpectVolume 392.7#
5147             ExpectSize 0, 5.0#
5148             ExpectSize 1, 5.0#
5149             ExpectSize 2, 20.0#
        Case 38
5151             ExpectVolume 12000.0#
5152             ExpectBound 0, -1, 0.0#
5153             ExpectBound 1, -1, 0.0#
5154             ExpectBound 2, -1, 0.0#
5155             ExpectBound 0, 1, 100.0#
5156             ExpectBound 1, 1, 60.0#
5157             ExpectBound 2, 1, 2.0#
5158             ExpectSheet "bend_radius", 1.0#
5159             ExpectSheet "k_factor", 0.44#
5160             ExpectSheet "thickness", 2.0#
        Case 39
5162             ExpectVolume 15000.0#
5163             ExpectBound 0, -1, 0.0#
5164             ExpectBound 1, -1, 0.0#
5165             ExpectBound 2, -1, 0.0#
5166             ExpectBound 0, 1, 100.0#
5167             ExpectBound 1, 1, 60.0#
5168             ExpectBound 2, 1, 2.5#
5169             ExpectSheet "bend_radius", 1.0#
5170             ExpectSheet "k_factor", 0.44#
5171             ExpectSheet "thickness", 2.5#
        Case 40
5173             ExpectVolume 15428.32#
5174             ExpectBound 0, -1, 0.0#
5175             ExpectBound 1, -1, 0.0#
5176             ExpectBound 2, -1, 0.0#
5177             ExpectBound 0, 1, 100.0#
5178             ExpectBound 2, 1, 20.0#
5179             ExpectSheet "bend_radius", 1.0#
5180             ExpectSheet "k_factor", 0.44#
5181             ExpectSheet "thickness", 2.0#
        Case 41
5183             ExpectVolume 16428.32#
5184             ExpectBound 0, -1, 0.0#
5185             ExpectBound 1, -1, 0.0#
5186             ExpectBound 2, -1, 0.0#
5187             ExpectBound 0, 1, 100.0#
5188             ExpectBound 2, 1, 25.0#
5189             ExpectSheet "bend_radius", 1.0#
5190             ExpectSheet "k_factor", 0.44#
5191             ExpectSheet "thickness", 2.0#
        Case 42
5193             ExpectSheet "bend_radius", 1.0#
5194             ExpectSheet "k_factor", 0.44#
5195             ExpectSheet "thickness", 2.0#
        Case 43
5197             ExpectSheet "bend_radius", 1.0#
5198             ExpectSheet "k_factor", 0.44#
5199             ExpectSheet "thickness", 2.0#
        Case 44
5201             ExpectSheet "bend_radius", 1.0#
5202             ExpectSheet "k_factor", 0.44#
5203             ExpectSheet "thickness", 2.0#
        Case 45
5205             ExpectBound 0, -1, 0.0#
5206             ExpectBound 1, -1, 0.0#
5207             ExpectBound 2, -1, 0.0#
5208             ExpectBound 0, 1, 100.0#
5209             ExpectBound 2, 1, 20.0#
5210             ExpectSheet "bend_radius", 1.0#
5211             ExpectSheet "k_factor", 0.44#
5212             ExpectSheet "thickness", 2.0#
        Case 46
5214             ExpectBound 0, -1, 0.0#
5215             ExpectBound 1, -1, 0.0#
5216             ExpectBound 2, -1, 0.0#
5217             ExpectBound 0, 1, 100.0#
5218             ExpectBound 2, 1, 20.0#
5219             ExpectSheet "bend_radius", 1.0#
5220             ExpectSheet "k_factor", 0.44#
5221             ExpectSheet "thickness", 2.0#
        Case 47
5223             ExpectVolume 15428.32#
5224             ExpectBound 0, -1, 0.0#
5225             ExpectBound 1, -1, 0.0#
5226             ExpectBound 2, -1, 0.0#
5227             ExpectBound 0, 1, 100.0#
5228             ExpectBound 2, 1, 20.0#
5229             ExpectSheet "bend_radius", 1.0#
5230             ExpectSheet "k_factor", 0.44#
5231             ExpectSheet "thickness", 2.0#
        Case 49
5233             ExpectBound 0, -1, 0.0#
5234             ExpectBound 1, -1, 0.0#
5235             ExpectBound 2, -1, 0.0#
5236             ExpectBound 2, 1, 20.0#
5237             ExpectSheet "bend_radius", 1.0#
5238             ExpectSheet "k_factor", 0.44#
5239             ExpectSheet "thickness", 2.0#
        Case 50
5241             ExpectBound 0, -1, 0.0#
5242             ExpectBound 1, -1, 0.0#
5243             ExpectBound 2, -1, 0.0#
5244             ExpectBound 2, 1, 20.0#
5245             ExpectSheet "bend_radius", 1.0#
5246             ExpectSheet "k_factor", 0.44#
5247             ExpectSheet "thickness", 2.0#
        Case 51
5249             ExpectBound 0, -1, 0.0#
5250             ExpectBound 1, -1, 0.0#
5251             ExpectBound 2, -1, 0.0#
5252             ExpectBound 2, 1, 20.0#
5253             ExpectSheet "bend_radius", 1.0#
5254             ExpectSheet "k_factor", 0.44#
5255             ExpectSheet "thickness", 2.0#
        Case 52
5257             ExpectBound 0, -1, 0.0#
5258             ExpectBound 1, -1, 0.0#
5259             ExpectBound 2, -1, 0.0#
5260             ExpectBound 2, 1, 20.0#
5261             ExpectSheet "bend_radius", 1.0#
5262             ExpectSheet "k_factor", 0.44#
5263             ExpectSheet "thickness", 2.0#
        Case 53
5265             ExpectBound 0, -1, 0.0#
5266             ExpectBound 1, -1, 0.0#
5267             ExpectBound 2, -1, 0.0#
5268             ExpectBound 2, 1, 20.0#
5269             ExpectSheet "bend_radius", 1.0#
5270             ExpectSheet "k_factor", 0.44#
5271             ExpectSheet "thickness", 2.0#
        Case 54
5273             ExpectBound 0, -1, 0.0#
5274             ExpectBound 1, -1, 0.0#
5275             ExpectBound 2, -1, 0.0#
5276             ExpectBound 2, 1, 20.0#
5277             ExpectSheet "bend_radius", 1.0#
5278             ExpectSheet "k_factor", 0.44#
5279             ExpectSheet "thickness", 2.0#
        Case 55
5281             ExpectVolume 16970.8#
5282             ExpectSheet "bend_radius", 1.0#
5283             ExpectSheet "k_factor", 0.44#
5284             ExpectSheet "thickness", 2.0#
        Case 56
5286             ExpectVolume 17027.88#
5287             ExpectSheet "bend_radius", 1.0#
5288             ExpectSheet "k_factor", 0.44#
5289             ExpectSheet "thickness", 2.0#
        Case 60
5291             ExpectVolume 16970.8#
5292             ExpectSheet "bend_radius", 1.0#
5293             ExpectSheet "k_factor", 0.44#
5294             ExpectSheet "thickness", 2.0#
        Case 61
5296             ExpectSheet "bend_radius", 1.0#
5297             ExpectSheet "k_factor", 0.44#
5298             ExpectSheet "thickness", 2.0#
        Case 62
5300             ExpectBound 0, -1, 0.0#
5301             ExpectBound 1, -1, 0.0#
5302             ExpectBound 2, -1, 0.0#
5303             ExpectBound 2, 1, 20.0#
5304             ExpectSheet "bend_radius", 1.0#
5305             ExpectSheet "k_factor", 0.44#
5306             ExpectSheet "thickness", 2.0#
        Case 63
5308             ExpectVolume 15428.32#
5309             ExpectSheet "bend_radius", 1.0#
5310             ExpectSheet "k_factor", 0.44#
5311             ExpectSheet "thickness", 2.0#
        Case 64
5313             ExpectVolume 15428.32#
5314             ExpectSheet "bend_radius", 1.0#
5315             ExpectSheet "k_factor", 0.44#
5316             ExpectSheet "thickness", 2.0#
        Case 65
5318             ExpectVolume 15428.32#
5319             ExpectSheet "bend_radius", 1.0#
5320             ExpectSheet "k_factor", 0.44#
5321             ExpectSheet "thickness", 2.0#
        Case 66
5323             ExpectVolume 15428.32#
5324             ExpectSheet "bend_radius", 1.0#
5325             ExpectSheet "k_factor", 0.44#
5326             ExpectSheet "thickness", 2.0#
        Case 67
5328             ExpectVolume 11996.14#
5329             ExpectBound 0, -1, 0.0#
5330             ExpectBound 1, -1, 0.0#
5331             ExpectBound 2, -1, 0.0#
5332             ExpectBound 0, 1, 100.0#
5333             ExpectBound 1, 1, 60.0#
5334             ExpectBound 2, 1, 2.0#
5335             ExpectSheet "bend_radius", 1.0#
5336             ExpectSheet "k_factor", 0.44#
5337             ExpectSheet "thickness", 2.0#
        Case 68
5339             ExpectVolume 11989.27#
5340             ExpectBound 0, -1, 0.0#
5341             ExpectBound 1, -1, 0.0#
5342             ExpectBound 2, -1, 0.0#
5343             ExpectBound 0, 1, 100.0#
5344             ExpectBound 1, 1, 60.0#
5345             ExpectBound 2, 1, 2.0#
5346             ExpectSheet "bend_radius", 1.0#
5347             ExpectSheet "k_factor", 0.44#
5348             ExpectSheet "thickness", 2.0#
        Case 69
5350             ExpectVolume 11984.55#
5351             ExpectBound 0, -1, 0.0#
5352             ExpectBound 1, -1, 0.0#
5353             ExpectBound 2, -1, 0.0#
5354             ExpectBound 0, 1, 100.0#
5355             ExpectBound 1, 1, 60.0#
5356             ExpectBound 2, 1, 2.0#
5357             ExpectSheet "bend_radius", 1.0#
5358             ExpectSheet "k_factor", 0.44#
5359             ExpectSheet "thickness", 2.0#
        Case 70
5361             ExpectVolume 11943.45#
5362             ExpectBound 0, -1, 0.0#
5363             ExpectBound 1, -1, 0.0#
5364             ExpectBound 2, -1, 0.0#
5365             ExpectBound 0, 1, 100.0#
5366             ExpectBound 1, 1, 60.0#
5367             ExpectBound 2, 1, 2.0#
5368             ExpectSheet "bend_radius", 1.0#
5369             ExpectSheet "k_factor", 0.44#
5370             ExpectSheet "thickness", 2.0#
        Case 71
5372             ExpectVolume 11830.35#
5373             ExpectBound 0, -1, 0.0#
5374             ExpectBound 1, -1, 0.0#
5375             ExpectBound 2, -1, 0.0#
5376             ExpectBound 0, 1, 100.0#
5377             ExpectBound 1, 1, 60.0#
5378             ExpectBound 2, 1, 2.0#
5379             ExpectSheet "bend_radius", 1.0#
5380             ExpectSheet "k_factor", 0.44#
5381             ExpectSheet "thickness", 2.0#
        Case 72
5383             ExpectVolume 11660.71#
5384             ExpectBound 0, -1, 0.0#
5385             ExpectBound 1, -1, 0.0#
5386             ExpectBound 2, -1, 0.0#
5387             ExpectBound 0, 1, 100.0#
5388             ExpectBound 1, 1, 60.0#
5389             ExpectBound 2, 1, 2.0#
5390             ExpectSheet "bend_radius", 1.0#
5391             ExpectSheet "k_factor", 0.44#
5392             ExpectSheet "thickness", 2.0#
        Case 73
5394             ExpectVolume 11660.71#
5395             ExpectBound 0, -1, 0.0#
5396             ExpectBound 1, -1, 0.0#
5397             ExpectBound 2, -1, 0.0#
5398             ExpectBound 0, 1, 100.0#
5399             ExpectBound 1, 1, 60.0#
5400             ExpectBound 2, 1, 2.0#
5401             ExpectSheet "bend_radius", 1.0#
5402             ExpectSheet "k_factor", 0.44#
5403             ExpectSheet "thickness", 2.0#
        Case 97
5405             ExpectVolume 792.06#
5406             ExpectBound 0, -1, -11.0#
5407             ExpectBound 1, -1, -0.997#
5408             ExpectBound 2, -1, -11.0#
5409             ExpectBound 0, 1, 11.0#
5410             ExpectBound 1, 1, 20.997#
5411             ExpectBound 2, 1, 11.0#
        Case 98
5413             ExpectVolume 792.06#
5414             ExpectBound 0, -1, -11.0#
5415             ExpectBound 1, -1, -20.997#
5416             ExpectBound 2, -1, -11.0#
5417             ExpectBound 0, 1, 11.0#
5418             ExpectBound 1, 1, 0.997#
5419             ExpectBound 2, 1, 11.0#
        Case 99
5421             ExpectVolume 792.06#
5422             ExpectBound 0, -1, -11.0#
5423             ExpectBound 1, -1, -0.997#
5424             ExpectBound 2, -1, -11.0#
5425             ExpectBound 0, 1, 11.0#
5426             ExpectBound 1, 1, 20.997#
5427             ExpectBound 2, 1, 11.0#
        Case 100
5429             ExpectVolume 792.06#
5430             ExpectBound 0, -1, -11.0#
5431             ExpectBound 1, -1, -0.997#
5432             ExpectBound 2, -1, -11.0#
5433             ExpectBound 0, 1, 11.0#
5434             ExpectBound 1, 1, 20.997#
5435             ExpectBound 2, 1, 11.0#
        Case 101
5437             ExpectVolume 792.06#
5438             ExpectBound 0, -1, -11.0#
5439             ExpectBound 1, -1, -0.997#
5440             ExpectBound 2, -1, -11.0#
5441             ExpectBound 0, 1, 11.0#
5442             ExpectBound 1, 1, 20.997#
5443             ExpectBound 2, 1, 11.0#
        Case 102
5445             ExpectVolume 1580.51#
5446             ExpectBound 1, -1, -1.0#
5447             ExpectBound 1, 1, 1.0#
5448             ExpectSize 0, 59.512#
5449             ExpectSize 1, 2.0#
5450             ExpectSize 2, 57.023#
        Case 103
5452             ExpectBound 1, -1, -0.997#
5453             ExpectBound 1, 1, 20.998#
5454             ExpectSize 0, 28.612#
5455             ExpectSize 1, 21.995#
5456             ExpectSize 2, 28.173#
        Case 104
5458             ExpectBound 0, -1, -11.0#
5459             ExpectBound 1, -1, -0.997#
5460             ExpectBound 2, -1, -11.0#
5461             ExpectBound 0, 1, 11.0#
5462             ExpectBound 2, 1, 11.0#
        Case 105
5464             ExpectVolume 9608.63#
5465             ExpectBound 0, -1, 0.0#
5466             ExpectBound 1, -1, 0.0#
5467             ExpectBound 2, -1, 0.0#
5468             ExpectBound 0, 1, 40.0#
5469             ExpectBound 1, 1, 30.0#
5470             ExpectBound 2, 1, 30.0#
    End Select
5472     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5476     Select Case index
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
5503     Select Case index
        Case 9
5505             If number = 1 Then CandidateName = "fillet3-edge-vertices-mark1"
5506             If number = 2 Then CandidateName = "featurefillet-edge-vertices-mark1"
5507             If number = 3 Then CandidateName = "fillet3-edge-vertices-mark0"
5508             If number = 4 Then CandidateName = "modeldoc-fillet3-edge-vertices-mark1"
        Case 10
5510             If number = 1 Then CandidateName = "fillet3-edge-vertices-mark1"
5511             If number = 2 Then CandidateName = "featurefillet-edge-vertices-mark1"
5512             If number = 3 Then CandidateName = "fillet3-edge-vertices-mark0"
5513             If number = 4 Then CandidateName = "modeldoc-fillet3-edge-vertices-mark1"
        Case 49
5515             If number = 1 Then CandidateName = "length-less-thickness"
5516             If number = 2 Then CandidateName = "profile-less-thickness"
5517             If number = 3 Then CandidateName = "offset-less-thickness"
5518             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5520             If number = 1 Then CandidateName = "length-less-thickness"
5521             If number = 2 Then CandidateName = "profile-less-thickness"
5522             If number = 3 Then CandidateName = "offset-less-thickness"
5523             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5525             If number = 1 Then CandidateName = "length-less-thickness"
5526             If number = 2 Then CandidateName = "profile-less-thickness"
5527             If number = 3 Then CandidateName = "offset-less-thickness"
5528             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5530             If number = 1 Then CandidateName = "length-less-thickness"
5531             If number = 2 Then CandidateName = "profile-less-thickness"
5532             If number = 3 Then CandidateName = "offset-less-thickness"
5533             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5535             If number = 1 Then CandidateName = "length-less-thickness"
5536             If number = 2 Then CandidateName = "profile-less-thickness"
5537             If number = 3 Then CandidateName = "offset-less-thickness"
5538             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5540             If number = 1 Then CandidateName = "length-less-thickness"
5541             If number = 2 Then CandidateName = "profile-less-thickness"
5542             If number = 3 Then CandidateName = "offset-less-thickness"
5543             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5545             If number = 1 Then CandidateName = "reverse-false"
5546             If number = 2 Then CandidateName = "reverse-true"
5547             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5548             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5550             If number = 1 Then CandidateName = "reverse-false"
5551             If number = 2 Then CandidateName = "reverse-true"
5552             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5553             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5555             If number = 1 Then CandidateName = "reverse-false"
5556             If number = 2 Then CandidateName = "reverse-true"
5557             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5558             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5560             If number = 1 Then CandidateName = "reverse-false"
5561             If number = 2 Then CandidateName = "reverse-true"
5562             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5563             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5565             If number = 1 Then CandidateName = "length-less-thickness"
5566             If number = 2 Then CandidateName = "profile-less-thickness"
5567             If number = 3 Then CandidateName = "offset-less-thickness"
5568             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5570             If number = 1 Then CandidateName = "edge-distance-align1"
5571             If number = 2 Then CandidateName = "edge-distance-align2"
5572             If number = 3 Then CandidateName = "face-distance-align1"
5573             If number = 4 Then CandidateName = "face-distance-align2"
5574             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5576             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5577             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5578             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5579             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5580             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5581             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5582             If number = 7 Then CandidateName = "edge-start-vertex"
5583             If number = 8 Then CandidateName = "curve-start-vertex"
5584             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 98
5586             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5587             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5588             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5589             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5590             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5591             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5592             If number = 7 Then CandidateName = "edge-start-vertex"
5593             If number = 8 Then CandidateName = "curve-start-vertex"
5594             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5596             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5597             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5598             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5599             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5600             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5601             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5602             If number = 7 Then CandidateName = "edge-start-vertex"
5603             If number = 8 Then CandidateName = "curve-start-vertex"
5604             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5606             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5607             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5608             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5609             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5610             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5611             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5612             If number = 7 Then CandidateName = "edge-start-vertex"
5613             If number = 8 Then CandidateName = "curve-start-vertex"
5614             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5616             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5617             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5618             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5619             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5620             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5621             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5622             If number = 7 Then CandidateName = "edge-start-vertex"
5623             If number = 8 Then CandidateName = "curve-start-vertex"
5624             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5626             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5627             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5628             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5629             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5630             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5631             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5632             If number = 7 Then CandidateName = "edge-start-vertex"
5633             If number = 8 Then CandidateName = "curve-start-vertex"
5634             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5636             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5637             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5638             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5639             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5640             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5641             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5642             If number = 7 Then CandidateName = "edge-start-vertex"
5643             If number = 8 Then CandidateName = "curve-start-vertex"
5644             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5646             If number = 1 Then CandidateName = "segments-only-height-pitch"
5647             If number = 2 Then CandidateName = "first-pitch-before-insert"
5648             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5653     Select Case index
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
5765     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5769     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5775     Select Case index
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
5851             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5852             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5854             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5855             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5857             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5858             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5860             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5861             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5863             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5864             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5866             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5867             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5869             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5870             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5872             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5873             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5875             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5876             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5878             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5879             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5881             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5882             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5884             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5885             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5887             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5888             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5890             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5891             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5893             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5894             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5896             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5897             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5899             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5900             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5902             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5903             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5905             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5906             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5908             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5909             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5911             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5912             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5914             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5915             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5917             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5918             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5929             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5934     Select Case index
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
5967     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5970     doc.ClearSelection2 True
5971     StartSketch "XY", Nothing, 0.0#
5972     p = LocalPoint(0.0#, 0.0#, 0.0#)
5973     q = p
5974     p(0) = p(0) - 0.01#
5975     p(1) = p(1) - 0.015#
5976     q(0) = q(0) + 0.01#
5977     q(1) = q(1) + 0.015#
5978     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5979     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5981     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5982     EndEntity
5983     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5984     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5985     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5987     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5989     doc.SketchManager.InsertSketch True
5990     Set feature = NewestFeature()
5991     Remember "0", feature
5992     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5993     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5995     doc.ClearSelection2 True
5996     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5998     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6000     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6001     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6009     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6012     doc.ClearSelection2 True
6013     StartSketch "XY", Nothing, 0.0#
6014     p = LocalPoint(0.0#, 0.0#, 0.0#)
6015     q = p
6016     p(0) = p(0) - 0.01#
6017     p(1) = p(1) - 0.015#
6018     q(0) = q(0) + 0.01#
6019     q(1) = q(1) + 0.015#
6020     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6021     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6023     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6024     EndEntity
6025     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6026     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6027     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6029     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6031     doc.SketchManager.InsertSketch True
6032     Set feature = NewestFeature()
6033     Remember "0", feature
6034     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6037     doc.ClearSelection2 True
6038     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6040     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6042     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6043     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6052     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6055     doc.ClearSelection2 True
6056     StartSketch "XZ", Nothing, 0.0#
6057     p = LocalPoint(0.02#, 0.0#, 0.0#)
6058     q = LocalPoint(0.03#, 0.0#, 0.04#)
6059     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6060     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6062     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6063     EndEntity
6064     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6065     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6066     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6068     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6070     doc.SketchManager.InsertSketch True
6071     Set feature = NewestFeature()
6072     Remember "0", feature
6073     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6076     doc.ClearSelection2 True
6077     Set feature = Ref("last")
6078     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6080     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6082     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6084     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6086     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6087     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6099     doc.ClearSelection2 True
6100     StartSketch "XZ", Nothing, 0.0#
6101     p = LocalPoint(0.02#, 0.0#, 0.0#)
6102     q = LocalPoint(0.03#, 0.0#, 0.04#)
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
6117     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6120     doc.ClearSelection2 True
6121     Set feature = Ref("last")
6122     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6124     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6126     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6128     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6130     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6131     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6140     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6143     doc.ClearSelection2 True
6144     StartSketch "XY", Nothing, 0.0#
6145     p = LocalPoint(0.0#, 0.0#, 0.0#)
6146     q = p
6147     p(0) = p(0) - 0.01#
6148     p(1) = p(1) - 0.015#
6149     q(0) = q(0) + 0.01#
6150     q(1) = q(1) + 0.015#
6151     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6152     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6154     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6155     EndEntity
6156     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6157     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6158     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6160     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6162     doc.SketchManager.InsertSketch True
6163     Set feature = NewestFeature()
6164     Remember "0", feature
6165     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6168     doc.ClearSelection2 True
6169     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6171     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6173     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6174     Remember "1", feature
6175     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6178     doc.ClearSelection2 True
6179     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6180     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6182     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6183     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6192     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6195     doc.ClearSelection2 True
6196     StartSketch "XY", Nothing, 0.0#
6197     p = LocalPoint(0.0#, 0.0#, 0.0#)
6198     q = p
6199     p(0) = p(0) - 0.01#
6200     p(1) = p(1) - 0.015#
6201     q(0) = q(0) + 0.01#
6202     q(1) = q(1) + 0.015#
6203     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6204     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6206     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6207     EndEntity
6208     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6209     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6210     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6212     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6214     doc.SketchManager.InsertSketch True
6215     Set feature = NewestFeature()
6216     Remember "0", feature
6217     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6220     doc.ClearSelection2 True
6221     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6223     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6225     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6226     Remember "1", feature
6227     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6230     doc.ClearSelection2 True
6231     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6232     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6234     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6235     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6243     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6246     doc.ClearSelection2 True
6247     StartSketch "XY", Nothing, 0.0#
6248     p = LocalPoint(0.0#, 0.0#, 0.0#)
6249     q = p
6250     p(0) = p(0) - 0.01#
6251     p(1) = p(1) - 0.015#
6252     q(0) = q(0) + 0.01#
6253     q(1) = q(1) + 0.015#
6254     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6255     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6257     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6258     EndEntity
6259     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6260     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6261     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6263     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6265     doc.SketchManager.InsertSketch True
6266     Set feature = NewestFeature()
6267     Remember "0", feature
6268     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6271     doc.ClearSelection2 True
6272     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6274     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6276     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6277     Remember "1", feature
6278     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6281     doc.ClearSelection2 True
6282     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6284     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6285     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6286     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6294     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6297     doc.ClearSelection2 True
6298     StartSketch "XY", Nothing, 0.0#
6299     p = LocalPoint(0.0#, 0.0#, 0.0#)
6300     q = p
6301     p(0) = p(0) - 0.01#
6302     p(1) = p(1) - 0.015#
6303     q(0) = q(0) + 0.01#
6304     q(1) = q(1) + 0.015#
6305     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6306     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6308     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6309     EndEntity
6310     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6311     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6312     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6316     doc.SketchManager.InsertSketch True
6317     Set feature = NewestFeature()
6318     Remember "0", feature
6319     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6322     doc.ClearSelection2 True
6323     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6325     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6327     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6328     Remember "1", feature
6329     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6332     doc.ClearSelection2 True
6333     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6335     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6336     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6337     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6345     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6348     doc.ClearSelection2 True
6349     StartSketch "XY", Nothing, 0.0#
6350     p = LocalPoint(0.0#, 0.0#, 0.0#)
6351     q = p
6352     p(0) = p(0) - 0.01#
6353     p(1) = p(1) - 0.015#
6354     q(0) = q(0) + 0.01#
6355     q(1) = q(1) + 0.015#
6356     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6357     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6359     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6360     EndEntity
6361     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6362     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6363     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6365     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6367     doc.SketchManager.InsertSketch True
6368     Set feature = NewestFeature()
6369     Remember "0", feature
6370     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6373     doc.ClearSelection2 True
6374     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6376     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6378     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6379     Remember "1", feature
6380     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6383     doc.ClearSelection2 True
6384     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6385     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6387     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6388     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6389     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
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
6434     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6437     doc.ClearSelection2 True
6438     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6439     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6440     If Not IsFilletCandidate(probeCandidate) Then
6441         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6442         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6444         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6445         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6446         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6448         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6450     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6451     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6461     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6464     doc.ClearSelection2 True
6465     StartSketch "XY", Nothing, 0.0#
6466     p = LocalPoint(0.0#, 0.0#, 0.0#)
6467     q = p
6468     p(0) = p(0) - 0.01#
6469     p(1) = p(1) - 0.015#
6470     q(0) = q(0) + 0.01#
6471     q(1) = q(1) + 0.015#
6472     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6473     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6475     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6476     EndEntity
6477     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6478     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6479     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6481     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6483     doc.SketchManager.InsertSketch True
6484     Set feature = NewestFeature()
6485     Remember "0", feature
6486     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6489     doc.ClearSelection2 True
6490     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6492     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6494     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6495     Remember "1", feature
6496     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6499     doc.ClearSelection2 True
6500     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6501     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6502     If Not IsFilletCandidate(probeCandidate) Then
6503         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6504         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6506         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6507         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6508         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6510         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6512     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6513     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6521     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6524     doc.ClearSelection2 True
6525     StartSketch "XY", Nothing, 0.0#
6526     p = LocalPoint(0.0#, 0.0#, 0.0#)
6527     q = p
6528     p(0) = p(0) - 0.01#
6529     p(1) = p(1) - 0.015#
6530     q(0) = q(0) + 0.01#
6531     q(1) = q(1) + 0.015#
6532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6533     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6535     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6536     EndEntity
6537     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6538     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6539     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6541     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6543     doc.SketchManager.InsertSketch True
6544     Set feature = NewestFeature()
6545     Remember "0", feature
6546     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6549     doc.ClearSelection2 True
6550     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6552     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6554     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6555     Remember "1", feature
6556     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6559     doc.ClearSelection2 True
6560     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6562     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6563     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6564     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6572     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6575     doc.ClearSelection2 True
6576     StartSketch "XY", Nothing, 0.0#
6577     p = LocalPoint(0.0#, 0.0#, 0.0#)
6578     q = p
6579     p(0) = p(0) - 0.01#
6580     p(1) = p(1) - 0.015#
6581     q(0) = q(0) + 0.01#
6582     q(1) = q(1) + 0.015#
6583     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6584     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6586     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6587     EndEntity
6588     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6589     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6590     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6592     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6594     doc.SketchManager.InsertSketch True
6595     Set feature = NewestFeature()
6596     Remember "0", feature
6597     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6600     doc.ClearSelection2 True
6601     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6603     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6605     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6606     Remember "1", feature
6607     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6610     doc.ClearSelection2 True
6611     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6613     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6614     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6615     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6623     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6626     doc.ClearSelection2 True
6627     StartSketch "XY", Nothing, 0.0#
6628     p = LocalPoint(0.0#, 0.0#, 0.0#)
6629     q = p
6630     p(0) = p(0) - 0.01#
6631     p(1) = p(1) - 0.015#
6632     q(0) = q(0) + 0.01#
6633     q(1) = q(1) + 0.015#
6634     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6635     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6637     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6638     EndEntity
6639     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6640     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6641     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6643     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6645     doc.SketchManager.InsertSketch True
6646     Set feature = NewestFeature()
6647     Remember "0", feature
6648     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6651     doc.ClearSelection2 True
6652     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6654     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6656     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6657     Remember "1", feature
6658     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6661     doc.ClearSelection2 True
6662     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6663     If swMajor >= 34 Then
6664         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6666         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6669         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6671     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6672     Remember "2", feature
End Sub

Private Sub Build14()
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
6715     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6718     doc.ClearSelection2 True
6719     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6720     If swMajor >= 34 Then
6721         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6723         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6726         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6728     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6729     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6737     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6740     doc.ClearSelection2 True
6741     StartSketch "XY", Nothing, 0.0#
6742     p = LocalPoint(0.0#, 0.0#, 0.0#)
6743     q = p
6744     p(0) = p(0) - 0.01#
6745     p(1) = p(1) - 0.015#
6746     q(0) = q(0) + 0.01#
6747     q(1) = q(1) + 0.015#
6748     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6749     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6751     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6752     EndEntity
6753     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6754     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6755     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6757     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6759     doc.SketchManager.InsertSketch True
6760     Set feature = NewestFeature()
6761     Remember "0", feature
6762     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6765     doc.ClearSelection2 True
6766     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6768     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6770     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6771     Remember "1", feature
6772     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6775     doc.ClearSelection2 True
6776     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6777     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6778     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6786     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6789     doc.ClearSelection2 True
6790     StartSketch "XY", Nothing, 0.0#
6791     p = LocalPoint(0.0#, 0.0#, 0.0#)
6792     q = p
6793     p(0) = p(0) - 0.01#
6794     p(1) = p(1) - 0.015#
6795     q(0) = q(0) + 0.01#
6796     q(1) = q(1) + 0.015#
6797     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6798     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6800     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6801     EndEntity
6802     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6803     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6804     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6806     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6808     doc.SketchManager.InsertSketch True
6809     Set feature = NewestFeature()
6810     Remember "0", feature
6811     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6814     doc.ClearSelection2 True
6815     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6817     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6819     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6820     Remember "1", feature
6821     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6824     doc.ClearSelection2 True
6825     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6826     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6827     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6835     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6838     doc.ClearSelection2 True
6839     StartSketch "XY", Nothing, 0.0#
6840     p = LocalPoint(0.0#, 0.0#, 0.0#)
6841     q = p
6842     p(0) = p(0) - 0.01#
6843     p(1) = p(1) - 0.015#
6844     q(0) = q(0) + 0.01#
6845     q(1) = q(1) + 0.015#
6846     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6847     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6849     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6850     EndEntity
6851     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6852     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6853     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6855     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6857     doc.SketchManager.InsertSketch True
6858     Set feature = NewestFeature()
6859     Remember "0", feature
6860     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6863     doc.ClearSelection2 True
6864     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6866     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6868     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6869     Remember "1", feature
6870     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6873     doc.ClearSelection2 True
6874     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6876     doc.InsertFeatureShell 0.0015#, False
6877     Set feature = NewestFeature()
6878     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6880     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6881     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6889     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6892     doc.ClearSelection2 True
6893     StartSketch "XY", Nothing, 0.0#
6894     p = LocalPoint(0.0#, 0.0#, 0.0#)
6895     q = p
6896     p(0) = p(0) - 0.01#
6897     p(1) = p(1) - 0.015#
6898     q(0) = q(0) + 0.01#
6899     q(1) = q(1) + 0.015#
6900     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6901     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6903     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6904     EndEntity
6905     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6906     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6907     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6909     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6911     doc.SketchManager.InsertSketch True
6912     Set feature = NewestFeature()
6913     Remember "0", feature
6914     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6917     doc.ClearSelection2 True
6918     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6920     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6922     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6923     Remember "1", feature
6924     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6927     doc.ClearSelection2 True
6928     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6930     doc.InsertFeatureShell 0.002#, False
6931     Set feature = NewestFeature()
6932     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6934     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6935     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6946     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6949     doc.ClearSelection2 True
6950     StartSketch "XY", Nothing, 0.0#
6951     p = LocalPoint(0.0#, 0.0#, 0.0#)
6952     q = LocalPoint(0.06#, 0.04#, 0.0#)
6953     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6954     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6956     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6957     EndEntity
6958     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6959     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6960     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6962     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6964     doc.SketchManager.InsertSketch True
6965     Set feature = NewestFeature()
6966     Remember "0", feature
6967     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6970     doc.ClearSelection2 True
6971     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6973     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6975     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6976     Remember "1", feature
6977     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6980     doc.ClearSelection2 True
6981     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6982     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6984     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6985     Remember "hole", feature
6986     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6989     doc.ClearSelection2 True
6990     Set axis1 = WorldAxis(1, 0, 0)
6991     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6993     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6995     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6997     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6998     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7000     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7002     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7003     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7014     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7017     doc.ClearSelection2 True
7018     StartSketch "XY", Nothing, 0.0#
7019     p = LocalPoint(0.0#, 0.0#, 0.0#)
7020     q = LocalPoint(0.06#, 0.04#, 0.0#)
7021     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7022     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7024     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7025     EndEntity
7026     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7027     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7028     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7030     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7032     doc.SketchManager.InsertSketch True
7033     Set feature = NewestFeature()
7034     Remember "0", feature
7035     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7038     doc.ClearSelection2 True
7039     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7041     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7043     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7044     Remember "1", feature
7045     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7048     doc.ClearSelection2 True
7049     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7050     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7052     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7053     Remember "hole", feature
7054     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7055     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7057     doc.ClearSelection2 True
7058     Set axis1 = WorldAxis(1, 0, 0)
7059     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7061     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7063     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7065     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7066     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7068     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7070     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7071     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7080     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7083     doc.ClearSelection2 True
7084     StartSketch "XY", Nothing, 0.0#
7085     p = LocalPoint(0.0#, 0.0#, 0.0#)
7086     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7087     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7089     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7090     EndEntity
7091     Require segment, "Sketch entity creation failed"
7092     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7094     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7096     doc.SketchManager.InsertSketch True
7097     Set feature = NewestFeature()
7098     Remember "0", feature
7099     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7102     doc.ClearSelection2 True
7103     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7105     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7107     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7108     Remember "1", feature
7109     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7112     doc.ClearSelection2 True
7113     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7114     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7116     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7117     Remember "hole", feature
7118     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7121     doc.ClearSelection2 True
7122     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7124     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7126     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7127     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7129     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7131     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7132     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
7145     StartSketch "XY", Nothing, 0.0#
7146     p = LocalPoint(0.0#, 0.0#, 0.0#)
7147     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7148     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7150     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7151     EndEntity
7152     Require segment, "Sketch entity creation failed"
7153     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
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
7170     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7175     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7177     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7178     Remember "hole", feature
7179     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7182     doc.ClearSelection2 True
7183     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7185     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7187     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7188     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7190     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7192     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7193     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7201     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7204     doc.ClearSelection2 True
7205     StartSketch "XY", Nothing, 0.0#
7206     p = LocalPoint(0.0#, 0.0#, 0.0#)
7207     q = p
7208     p(0) = p(0) - 0.01#
7209     p(1) = p(1) - 0.015#
7210     q(0) = q(0) + 0.01#
7211     q(1) = q(1) + 0.015#
7212     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7213     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7215     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7216     EndEntity
7217     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7218     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7219     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7223     doc.SketchManager.InsertSketch True
7224     Set feature = NewestFeature()
7225     Remember "0", feature
7226     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7229     doc.ClearSelection2 True
7230     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7232     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7234     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7235     Remember "1", feature
7236     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7239     doc.ClearSelection2 True
7240     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7241     p = LocalPoint(0.0#, 0.015#, 0.005#)
7242     q = p
7243     p(0) = p(0) - 0.0025#
7244     p(1) = p(1) - 0.0025#
7245     q(0) = q(0) + 0.0025#
7246     q(1) = q(1) + 0.0025#
7247     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7248     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7250     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7251     EndEntity
7252     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7253     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7254     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7256     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7258     doc.SketchManager.InsertSketch True
7259     Set feature = NewestFeature()
7260     Remember "boss_profile", feature
7261     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7264     doc.ClearSelection2 True
7265     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7267     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7269     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7270     Remember "boss", feature
7271     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7274     doc.ClearSelection2 True
7275     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7277     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7279     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7280     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7282     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7284     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7285     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7293     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
7297     StartSketch "XY", Nothing, 0.0#
7298     p = LocalPoint(0.0#, 0.0#, 0.0#)
7299     q = p
7300     p(0) = p(0) - 0.01#
7301     p(1) = p(1) - 0.015#
7302     q(0) = q(0) + 0.01#
7303     q(1) = q(1) + 0.015#
7304     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7305     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7307     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7308     EndEntity
7309     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7310     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7311     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7315     doc.SketchManager.InsertSketch True
7316     Set feature = NewestFeature()
7317     Remember "0", feature
7318     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7321     doc.ClearSelection2 True
7322     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7324     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7326     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7327     Remember "1", feature
7328     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7331     doc.ClearSelection2 True
7332     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7333     p = LocalPoint(0.0#, 0.015#, 0.005#)
7334     q = p
7335     p(0) = p(0) - 0.003#
7336     p(1) = p(1) - 0.0025#
7337     q(0) = q(0) + 0.003#
7338     q(1) = q(1) + 0.0025#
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
7352     Remember "boss_profile", feature
7353     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7356     doc.ClearSelection2 True
7357     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7359     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7361     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7362     Remember "boss", feature
7363     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7366     doc.ClearSelection2 True
7367     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7369     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7371     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7372     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7374     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7376     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7377     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7386     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7389     doc.ClearSelection2 True
7390     StartSketch "XY", Nothing, 0.0#
7391     p = LocalPoint(0.0#, 0.0#, 0.0#)
7392     q = LocalPoint(0.03#, 0.0#, 0.0#)
7393     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7394     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7396     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7397     EndEntity
7398     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7400     segment.ConstructionGeometry = False
7401     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7402     p = LocalPoint(0.03#, 0.0#, 0.0#)
7403     q = LocalPoint(0.04#, 0.01#, 0.0#)
7404     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7405     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7406     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7408     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7409     EndEntity
7410     Require segment, "Sketch entity creation failed"
7411     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7412     p = LocalPoint(0.04#, 0.01#, 0.0#)
7413     q = LocalPoint(0.04#, 0.03#, 0.0#)
7414     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7415     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7417     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7418     EndEntity
7419     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7421     segment.ConstructionGeometry = False
7422     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7426     doc.SketchManager.InsertSketch True
7427     Set feature = NewestFeature()
7428     Remember "path", feature
7429     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7432     doc.ClearSelection2 True
7433     StartSketch "YZ", Nothing, 0.0#
7434     p = LocalPoint(0.0#, 0.0#, 0.0#)
7435     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7436     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7438     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7439     EndEntity
7440     Require segment, "Sketch entity creation failed"
7441     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7445     doc.SketchManager.InsertSketch True
7446     Set feature = NewestFeature()
7447     Remember "profile", feature
7448     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7451     doc.ClearSelection2 True
7452     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7454     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7455     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7457     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7459     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7460     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7469     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7472     doc.ClearSelection2 True
7473     StartSketch "XY", Nothing, 0.0#
7474     p = LocalPoint(0.0#, 0.0#, 0.0#)
7475     q = LocalPoint(0.03#, 0.0#, 0.0#)
7476     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7477     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7479     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7480     EndEntity
7481     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7483     segment.ConstructionGeometry = False
7484     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7485     p = LocalPoint(0.03#, 0.0#, 0.0#)
7486     q = LocalPoint(0.04#, 0.01#, 0.0#)
7487     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7488     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7489     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7491     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7492     EndEntity
7493     Require segment, "Sketch entity creation failed"
7494     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7495     p = LocalPoint(0.04#, 0.01#, 0.0#)
7496     q = LocalPoint(0.04#, 0.03#, 0.0#)
7497     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7498     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7500     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7501     EndEntity
7502     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7504     segment.ConstructionGeometry = False
7505     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7507     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7509     doc.SketchManager.InsertSketch True
7510     Set feature = NewestFeature()
7511     Remember "path", feature
7512     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7515     doc.ClearSelection2 True
7516     StartSketch "YZ", Nothing, 0.0#
7517     p = LocalPoint(0.0#, 0.0#, 0.0#)
7518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7519     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7521     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7522     EndEntity
7523     Require segment, "Sketch entity creation failed"
7524     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7528     doc.SketchManager.InsertSketch True
7529     Set feature = NewestFeature()
7530     Remember "profile", feature
7531     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7534     doc.ClearSelection2 True
7535     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7537     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7538     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7540     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7542     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7543     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7552     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
7556     StartSketch "XY", Nothing, 0.0#
7557     p = LocalPoint(0.0#, 0.0#, 0.0#)
7558     q = p
7559     p(0) = p(0) - 0.01#
7560     p(1) = p(1) - 0.01#
7561     q(0) = q(0) + 0.01#
7562     q(1) = q(1) + 0.01#
7563     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7564     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7566     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7567     EndEntity
7568     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7569     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7570     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7572     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7574     doc.SketchManager.InsertSketch True
7575     Set feature = NewestFeature()
7576     Remember "bottom", feature
7577     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7580     doc.ClearSelection2 True
7581     StartSketch "XY", Nothing, 0.03#
7582     p = LocalPoint(0.0#, 0.0#, 0.03#)
7583     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7584     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7586     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7587     EndEntity
7588     Require segment, "Sketch entity creation failed"
7589     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7593     doc.SketchManager.InsertSketch True
7594     Set feature = NewestFeature()
7595     Remember "top", feature
7596     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7599     doc.ClearSelection2 True
7600     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7602     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7603     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7605     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7607     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7608     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7617     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7620     doc.ClearSelection2 True
7621     StartSketch "XY", Nothing, 0.0#
7622     p = LocalPoint(0.0#, 0.0#, 0.0#)
7623     q = p
7624     p(0) = p(0) - 0.01#
7625     p(1) = p(1) - 0.01#
7626     q(0) = q(0) + 0.01#
7627     q(1) = q(1) + 0.01#
7628     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7629     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7631     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7632     EndEntity
7633     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7634     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7635     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7637     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7639     doc.SketchManager.InsertSketch True
7640     Set feature = NewestFeature()
7641     Remember "bottom", feature
7642     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7645     doc.ClearSelection2 True
7646     StartSketch "XY", Nothing, 0.04#
7647     p = LocalPoint(0.0#, 0.0#, 0.04#)
7648     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7649     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7651     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7652     EndEntity
7653     Require segment, "Sketch entity creation failed"
7654     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7656     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7658     doc.SketchManager.InsertSketch True
7659     Set feature = NewestFeature()
7660     Remember "top", feature
7661     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7664     doc.ClearSelection2 True
7665     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7667     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7668     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7670     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7672     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7673     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7682     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7685     doc.ClearSelection2 True
7686     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7688     Set feature = doc.FirstFeature()
7689     Remember "0", feature
7690     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7693     doc.ClearSelection2 True
7694     StartSketch "XY", Nothing, 0.0#
7695     p = LocalPoint(0.0#, 0.0#, 0.0#)
7696     q = p
7697     p(0) = p(0) - 0.01#
7698     p(1) = p(1) - 0.015#
7699     q(0) = q(0) + 0.01#
7700     q(1) = q(1) + 0.015#
7701     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7702     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7704     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7705     EndEntity
7706     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7707     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7708     Set widthDimension = lastDimension
7709     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7713     doc.SketchManager.InsertSketch True
7714     Set feature = NewestFeature()
7715     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7716     Set widthDimension = Nothing
7717     Remember "1", feature
7718     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7721     doc.ClearSelection2 True
7722     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7724     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7726     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7727     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7729     Set display = feature.GetFirstDisplayDimension()
7730     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7732     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7733     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7742     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7745     doc.ClearSelection2 True
7746     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7748     Set feature = doc.FirstFeature()
7749     Remember "0", feature
7750     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7753     doc.ClearSelection2 True
7754     StartSketch "XY", Nothing, 0.0#
7755     p = LocalPoint(0.0#, 0.0#, 0.0#)
7756     q = p
7757     p(0) = p(0) - 0.0125#
7758     p(1) = p(1) - 0.015#
7759     q(0) = q(0) + 0.0125#
7760     q(1) = q(1) + 0.015#
7761     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7762     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7764     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7765     EndEntity
7766     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7767     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7768     Set widthDimension = lastDimension
7769     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7771     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7773     doc.SketchManager.InsertSketch True
7774     Set feature = NewestFeature()
7775     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7776     Set widthDimension = Nothing
7777     Remember "1", feature
7778     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7781     doc.ClearSelection2 True
7782     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7784     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7786     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7787     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7789     Set display = feature.GetFirstDisplayDimension()
7790     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7792     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7793     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7800     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7803     doc.ClearSelection2 True
7804     StartSketch "XY", Nothing, 0.015#
7805     p = LocalPoint(0.0#, 0.0#, 0.015#)
7806     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7807     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7809     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7810     EndEntity
7811     Require segment, "Sketch entity creation failed"
7812     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7814     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7816     doc.SketchManager.InsertSketch True
7817     Set feature = NewestFeature()
7818     Remember "0", feature
7819     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7822     doc.ClearSelection2 True
7823     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7825     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7827     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7828     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7835     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7838     doc.ClearSelection2 True
7839     StartSketch "XY", Nothing, 0.02#
7840     p = LocalPoint(0.0#, 0.0#, 0.02#)
7841     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7842     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7844     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7845     EndEntity
7846     Require segment, "Sketch entity creation failed"
7847     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7849     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7851     doc.SketchManager.InsertSketch True
7852     Set feature = NewestFeature()
7853     Remember "0", feature
7854     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7857     doc.ClearSelection2 True
7858     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7860     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7862     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7863     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7871     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7874     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7876     doc.SketchManager.Insert3DSketch True
7877     p = Array(0.0#, 0.0#, 0.0#)
7878     q = Array(0.02#, 0.0#, 0.0#)
7879     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7880     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7882     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7883     EndEntity
7884     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7886     segment.ConstructionGeometry = False
7887     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7888     p = Array(0.02#, 0.0#, 0.0#)
7889     q = Array(0.02#, 0.02#, 0.01#)
7890     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7891     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7893     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7894     EndEntity
7895     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7897     segment.ConstructionGeometry = False
7898     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7900     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7902     doc.SketchManager.Insert3DSketch True
7903     Set feature = NewestFeature()
7904     Remember "path", feature
7905     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7908     doc.ClearSelection2 True
7909     StartSketch "YZ", Nothing, 0.0#
7910     p = LocalPoint(0.0#, 0.0#, 0.0#)
7911     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7912     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7914     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7915     EndEntity
7916     Require segment, "Sketch entity creation failed"
7917     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7919     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7921     doc.SketchManager.InsertSketch True
7922     Set feature = NewestFeature()
7923     Remember "profile", feature
7924     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7927     doc.ClearSelection2 True
7928     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7930     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7931     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7933     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7935     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7936     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7944     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7947     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7949     doc.SketchManager.Insert3DSketch True
7950     p = Array(0.0#, 0.0#, 0.0#)
7951     q = Array(0.02#, 0.0#, 0.0#)
7952     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7953     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7955     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7956     EndEntity
7957     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7959     segment.ConstructionGeometry = False
7960     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7961     p = Array(0.02#, 0.0#, 0.0#)
7962     q = Array(0.02#, 0.02#, 0.015#)
7963     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7964     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7966     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7967     EndEntity
7968     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7970     segment.ConstructionGeometry = False
7971     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7973     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7975     doc.SketchManager.Insert3DSketch True
7976     Set feature = NewestFeature()
7977     Remember "path", feature
7978     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7979     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7981     doc.ClearSelection2 True
7982     StartSketch "YZ", Nothing, 0.0#
7983     p = LocalPoint(0.0#, 0.0#, 0.0#)
7984     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7985     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7987     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7988     EndEntity
7989     Require segment, "Sketch entity creation failed"
7990     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7994     doc.SketchManager.InsertSketch True
7995     Set feature = NewestFeature()
7996     Remember "profile", feature
7997     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8000     doc.ClearSelection2 True
8001     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8003     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8004     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8006     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8008     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8009     Remember "2", feature
End Sub

Private Sub Build35()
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
8029     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8053     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8059     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8061     doc.GraphicsRedraw2
8062     Set feature = lastFeature
8063     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8072     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8075     doc.ClearSelection2 True
8076     StartSketch "XY", Nothing, 0.0#
8077     p = LocalPoint(0.0#, 0.0#, 0.0#)
8078     q = p
8079     p(0) = p(0) - 0.01#
8080     p(1) = p(1) - 0.015#
8081     q(0) = q(0) + 0.01#
8082     q(1) = q(1) + 0.015#
8083     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8084     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8086     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8087     EndEntity
8088     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8089     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8090     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8092     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8094     doc.SketchManager.InsertSketch True
8095     Set feature = NewestFeature()
8096     Remember "0", feature
8097     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8100     doc.ClearSelection2 True
8101     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8103     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8105     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8106     Remember "1", feature
8107     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8110     doc.ClearSelection2 True
8111     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8113     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8115     doc.GraphicsRedraw2
8116     Set feature = lastFeature
8117     Remember "2", feature
8118     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8121     doc.ClearSelection2 True
8122     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8124     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8126     doc.GraphicsRedraw2
8127     Set feature = lastFeature
8128     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8135     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8138     doc.ClearSelection2 True
8139     StartSketch "XY", Nothing, 0.0#
8140     p = LocalPoint(0.0#, 0.0#, 0.0#)
8141     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
8142     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8144     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8145     EndEntity
8146     Require segment, "Sketch entity creation failed"
8147     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8149     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8151     doc.SketchManager.InsertSketch True
8152     Set feature = NewestFeature()
8153     Remember "0", feature
8154     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8157     doc.ClearSelection2 True
8158     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8160     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8162     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8163     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8171     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8174     doc.ClearSelection2 True
8175     StartSketch "XY", Nothing, 0.0#
8176     p = LocalPoint(0.0#, 0.0#, 0.0#)
8177     q = LocalPoint(0.1#, 0.06#, 0.0#)
8178     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8179     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8181     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8182     EndEntity
8183     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8184     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8185     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8187     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8189     doc.SketchManager.InsertSketch True
8190     Set feature = NewestFeature()
8191     Remember "0", feature
8192     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8195     doc.ClearSelection2 True
8196     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8197     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8205     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8208     doc.ClearSelection2 True
8209     StartSketch "XY", Nothing, 0.0#
8210     p = LocalPoint(0.0#, 0.0#, 0.0#)
8211     q = LocalPoint(0.1#, 0.06#, 0.0#)
8212     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8213     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8215     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8216     EndEntity
8217     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8218     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8219     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8223     doc.SketchManager.InsertSketch True
8224     Set feature = NewestFeature()
8225     Remember "0", feature
8226     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8229     doc.ClearSelection2 True
8230     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8231     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8240     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8243     doc.ClearSelection2 True
8244     StartSketch "XY", Nothing, 0.0#
8245     p = LocalPoint(0.0#, 0.0#, 0.0#)
8246     q = LocalPoint(0.1#, 0.06#, 0.0#)
8247     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8248     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8250     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8251     EndEntity
8252     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8253     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8254     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8256     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8258     doc.SketchManager.InsertSketch True
8259     Set feature = NewestFeature()
8260     Remember "0", feature
8261     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8264     doc.ClearSelection2 True
8265     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8266     Remember "1", feature
8267     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8270     doc.ClearSelection2 True
8271     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8272     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8273     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8282     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8285     doc.ClearSelection2 True
8286     StartSketch "XY", Nothing, 0.0#
8287     p = LocalPoint(0.0#, 0.0#, 0.0#)
8288     q = LocalPoint(0.1#, 0.06#, 0.0#)
8289     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8290     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8292     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8293     EndEntity
8294     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8295     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8296     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8298     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8300     doc.SketchManager.InsertSketch True
8301     Set feature = NewestFeature()
8302     Remember "0", feature
8303     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8306     doc.ClearSelection2 True
8307     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8308     Remember "1", feature
8309     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8312     doc.ClearSelection2 True
8313     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8314     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8315     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8324     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8327     doc.ClearSelection2 True
8328     StartSketch "XY", Nothing, 0.0#
8329     p = LocalPoint(0.0#, 0.0#, 0.0#)
8330     q = LocalPoint(0.1#, 0.06#, 0.0#)
8331     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8332     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8334     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8335     EndEntity
8336     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8337     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8338     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8340     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8342     doc.SketchManager.InsertSketch True
8343     Set feature = NewestFeature()
8344     Remember "0", feature
8345     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8348     doc.ClearSelection2 True
8349     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8350     Remember "1", feature
8351     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8354     doc.ClearSelection2 True
8355     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8356     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8357     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8366     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8369     doc.ClearSelection2 True
8370     StartSketch "XY", Nothing, 0.0#
8371     p = LocalPoint(0.0#, 0.0#, 0.0#)
8372     q = LocalPoint(0.1#, 0.06#, 0.0#)
8373     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8374     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8376     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8377     EndEntity
8378     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8379     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8380     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8382     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8384     doc.SketchManager.InsertSketch True
8385     Set feature = NewestFeature()
8386     Remember "0", feature
8387     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8390     doc.ClearSelection2 True
8391     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8392     Remember "1", feature
8393     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8396     doc.ClearSelection2 True
8397     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8398     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8399     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8408     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8411     doc.ClearSelection2 True
8412     StartSketch "XY", Nothing, 0.0#
8413     p = LocalPoint(0.0#, 0.0#, 0.0#)
8414     q = LocalPoint(0.1#, 0.06#, 0.0#)
8415     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8416     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8418     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8419     EndEntity
8420     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8421     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8422     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8426     doc.SketchManager.InsertSketch True
8427     Set feature = NewestFeature()
8428     Remember "0", feature
8429     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8432     doc.ClearSelection2 True
8433     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8434     Remember "1", feature
8435     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8438     doc.ClearSelection2 True
8439     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8440     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8441     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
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
8478     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8481     doc.ClearSelection2 True
8482     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8483     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8484     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8485     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8495     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8498     doc.ClearSelection2 True
8499     StartSketch "XY", Nothing, 0.0#
8500     p = LocalPoint(0.0#, 0.0#, 0.0#)
8501     q = LocalPoint(0.1#, 0.06#, 0.0#)
8502     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8503     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8505     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8506     EndEntity
8507     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8508     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8509     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8511     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8513     doc.SketchManager.InsertSketch True
8514     Set feature = NewestFeature()
8515     Remember "0", feature
8516     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8519     doc.ClearSelection2 True
8520     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8521     Remember "1", feature
8522     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8525     doc.ClearSelection2 True
8526     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8527     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8528     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8529     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8538     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8541     doc.ClearSelection2 True
8542     StartSketch "XY", Nothing, 0.0#
8543     p = LocalPoint(0.0#, 0.0#, 0.0#)
8544     q = LocalPoint(0.1#, 0.06#, 0.0#)
8545     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8546     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8548     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8549     EndEntity
8550     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8551     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8552     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8556     doc.SketchManager.InsertSketch True
8557     Set feature = NewestFeature()
8558     Remember "0", feature
8559     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8562     doc.ClearSelection2 True
8563     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8564     Remember "1", feature
8565     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8568     doc.ClearSelection2 True
8569     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8570     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8571     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8584     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8587     doc.ClearSelection2 True
8588     StartSketch "XY", Nothing, 0.0#
8589     p = LocalPoint(0.0#, 0.0#, 0.0#)
8590     q = LocalPoint(0.1#, 0.06#, 0.0#)
8591     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8592     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8594     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8595     EndEntity
8596     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8597     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8598     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8602     doc.SketchManager.InsertSketch True
8603     Set feature = NewestFeature()
8604     Remember "0", feature
8605     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8608     doc.ClearSelection2 True
8609     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8610     Remember "1", feature
8611     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8614     doc.ClearSelection2 True
8615     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8616     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8617     Set flangeEdges(0) = segment
8618     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8619     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8620     Set flangeEdges(1) = segment
8621     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8622     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8623     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8624     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8633     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8636     doc.ClearSelection2 True
8637     StartSketch "XY", Nothing, 0.0#
8638     p = LocalPoint(0.0#, 0.0#, 0.0#)
8639     q = LocalPoint(0.1#, 0.06#, 0.0#)
8640     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8641     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8643     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8644     EndEntity
8645     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8646     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8647     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8649     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8651     doc.SketchManager.InsertSketch True
8652     Set feature = NewestFeature()
8653     Remember "0", feature
8654     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8657     doc.ClearSelection2 True
8658     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8659     Remember "1", feature
8660     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8663     doc.ClearSelection2 True
8664     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8665     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8666     Set flangeEdges(0) = segment
8667     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8668     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8669     Set flangeEdges(1) = segment
8670     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8671     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8672     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8673     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8682     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8685     doc.ClearSelection2 True
8686     StartSketch "XY", Nothing, 0.0#
8687     p = LocalPoint(0.0#, 0.0#, 0.0#)
8688     q = LocalPoint(0.1#, 0.06#, 0.0#)
8689     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8690     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8692     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8693     EndEntity
8694     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8695     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8696     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8698     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8700     doc.SketchManager.InsertSketch True
8701     Set feature = NewestFeature()
8702     Remember "0", feature
8703     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8706     doc.ClearSelection2 True
8707     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8708     Remember "1", feature
8709     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8712     doc.ClearSelection2 True
8713     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8714     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8715     Set flangeEdges(0) = segment
8716     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8717     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8718     Set flangeEdges(1) = segment
8719     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8720     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8721     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8722     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8731     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8734     doc.ClearSelection2 True
8735     StartSketch "XY", Nothing, 0.0#
8736     p = LocalPoint(0.0#, 0.0#, 0.0#)
8737     q = LocalPoint(0.1#, 0.06#, 0.0#)
8738     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8739     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8741     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8742     EndEntity
8743     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8744     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8745     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8747     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8749     doc.SketchManager.InsertSketch True
8750     Set feature = NewestFeature()
8751     Remember "0", feature
8752     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8755     doc.ClearSelection2 True
8756     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8757     Remember "1", feature
8758     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
8762     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8763     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8764     Set flangeEdges(0) = segment
8765     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8766     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8767     Set flangeEdges(1) = segment
8768     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8769     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8770     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8771     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8780     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8783     doc.ClearSelection2 True
8784     StartSketch "XY", Nothing, 0.0#
8785     p = LocalPoint(0.0#, 0.0#, 0.0#)
8786     q = LocalPoint(0.1#, 0.06#, 0.0#)
8787     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8788     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8790     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8791     EndEntity
8792     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8793     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8794     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8796     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8798     doc.SketchManager.InsertSketch True
8799     Set feature = NewestFeature()
8800     Remember "0", feature
8801     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8804     doc.ClearSelection2 True
8805     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8806     Remember "1", feature
8807     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8810     doc.ClearSelection2 True
8811     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8812     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8813     Set flangeEdges(0) = segment
8814     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8815     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8816     Set flangeEdges(1) = segment
8817     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8818     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8819     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8820     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8829     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8832     doc.ClearSelection2 True
8833     StartSketch "XY", Nothing, 0.0#
8834     p = LocalPoint(0.0#, 0.0#, 0.0#)
8835     q = LocalPoint(0.1#, 0.06#, 0.0#)
8836     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8837     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8839     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8840     EndEntity
8841     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8842     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8843     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8845     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8847     doc.SketchManager.InsertSketch True
8848     Set feature = NewestFeature()
8849     Remember "0", feature
8850     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8853     doc.ClearSelection2 True
8854     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8855     Remember "1", feature
8856     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8859     doc.ClearSelection2 True
8860     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8861     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8862     Set flangeEdges(0) = segment
8863     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8864     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8865     Set flangeEdges(1) = segment
8866     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8867     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8868     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8869     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8878     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8881     doc.ClearSelection2 True
8882     StartSketch "XY", Nothing, 0.0#
8883     p = LocalPoint(0.0#, 0.0#, 0.0#)
8884     q = LocalPoint(0.1#, 0.06#, 0.0#)
8885     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8886     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8888     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8889     EndEntity
8890     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8891     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8892     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8894     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8896     doc.SketchManager.InsertSketch True
8897     Set feature = NewestFeature()
8898     Remember "0", feature
8899     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8902     doc.ClearSelection2 True
8903     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8904     Remember "1", feature
8905     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8908     doc.ClearSelection2 True
8909     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8910     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8911     Remember "2", feature
8912     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8915     doc.ClearSelection2 True
8916     p = Array(0.05#, 0.06#, 0.022#)
8917     p(2) = FlangeTop(p(2), 2, 1)
8918     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8919     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8928     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8931     doc.ClearSelection2 True
8932     StartSketch "XY", Nothing, 0.0#
8933     p = LocalPoint(0.0#, 0.0#, 0.0#)
8934     q = LocalPoint(0.1#, 0.06#, 0.0#)
8935     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8936     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8938     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8939     EndEntity
8940     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8941     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8942     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8944     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8946     doc.SketchManager.InsertSketch True
8947     Set feature = NewestFeature()
8948     Remember "0", feature
8949     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8952     doc.ClearSelection2 True
8953     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8954     Remember "1", feature
8955     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8958     doc.ClearSelection2 True
8959     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8960     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8961     Remember "2", feature
8962     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8965     doc.ClearSelection2 True
8966     p = Array(0.05#, 0.06#, 0.022#)
8967     p(2) = FlangeTop(p(2), 2, 1)
8968     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8969     Remember "3", feature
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
9017     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9020     doc.ClearSelection2 True
9021     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9022     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9023     Remember "2", feature
9024     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9027     doc.ClearSelection2 True
9028     p = Array(0.05#, 0.06#, 0.022#)
9029     p(2) = FlangeTop(p(2), 2, 1)
9030     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9031     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9040     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9043     doc.ClearSelection2 True
9044     StartSketch "XY", Nothing, 0.0#
9045     p = LocalPoint(0.0#, 0.0#, 0.0#)
9046     q = LocalPoint(0.1#, 0.06#, 0.0#)
9047     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9048     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9050     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9051     EndEntity
9052     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9053     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9054     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9056     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9058     doc.SketchManager.InsertSketch True
9059     Set feature = NewestFeature()
9060     Remember "0", feature
9061     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9064     doc.ClearSelection2 True
9065     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9066     Remember "1", feature
9067     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9070     doc.ClearSelection2 True
9071     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9072     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9073     Remember "2", feature
9074     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9077     doc.ClearSelection2 True
9078     p = Array(0.05#, 0.06#, 0.022#)
9079     p(2) = FlangeTop(p(2), 2, 1)
9080     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9081     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9090     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9093     doc.ClearSelection2 True
9094     StartSketch "XY", Nothing, 0.0#
9095     p = LocalPoint(0.0#, 0.0#, 0.0#)
9096     q = LocalPoint(0.1#, 0.06#, 0.0#)
9097     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9098     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9100     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9101     EndEntity
9102     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9103     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9104     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9106     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9108     doc.SketchManager.InsertSketch True
9109     Set feature = NewestFeature()
9110     Remember "0", feature
9111     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9114     doc.ClearSelection2 True
9115     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9116     Remember "1", feature
9117     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9120     doc.ClearSelection2 True
9121     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9122     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9123     Set flangeEdges(0) = segment
9124     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9125     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9126     Set flangeEdges(1) = segment
9127     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9128     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
9129     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9130     Remember "2", feature
9131     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9134     doc.ClearSelection2 True
9135     Set feature = FoldedFlatPattern()
9136     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9145     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9148     doc.ClearSelection2 True
9149     StartSketch "XY", Nothing, 0.0#
9150     p = LocalPoint(0.0#, 0.0#, 0.0#)
9151     q = LocalPoint(0.1#, 0.06#, 0.0#)
9152     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9153     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9155     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9156     EndEntity
9157     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9158     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9159     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9161     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9163     doc.SketchManager.InsertSketch True
9164     Set feature = NewestFeature()
9165     Remember "0", feature
9166     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9169     doc.ClearSelection2 True
9170     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9171     Remember "1", feature
9172     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9175     doc.ClearSelection2 True
9176     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9177     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
9178     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9187     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9188     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9190     doc.ClearSelection2 True
9191     StartSketch "XY", Nothing, 0.0#
9192     p = LocalPoint(0.0#, 0.0#, 0.0#)
9193     q = LocalPoint(0.1#, 0.06#, 0.0#)
9194     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9195     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9197     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9198     EndEntity
9199     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9200     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9201     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9203     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9205     doc.SketchManager.InsertSketch True
9206     Set feature = NewestFeature()
9207     Remember "0", feature
9208     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9211     doc.ClearSelection2 True
9212     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9213     Remember "1", feature
9214     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9217     doc.ClearSelection2 True
9218     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9219     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9220     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9229     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9232     doc.ClearSelection2 True
9233     StartSketch "XY", Nothing, 0.0#
9234     p = LocalPoint(0.0#, 0.0#, 0.0#)
9235     q = LocalPoint(0.1#, 0.06#, 0.0#)
9236     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9237     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9239     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9240     EndEntity
9241     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9242     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9243     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9245     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9247     doc.SketchManager.InsertSketch True
9248     Set feature = NewestFeature()
9249     Remember "0", feature
9250     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9253     doc.ClearSelection2 True
9254     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9255     Remember "1", feature
9256     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9259     doc.ClearSelection2 True
9260     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9261     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9262     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9271     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9274     doc.ClearSelection2 True
9275     StartSketch "XY", Nothing, 0.0#
9276     p = LocalPoint(0.0#, 0.0#, 0.0#)
9277     q = LocalPoint(0.1#, 0.06#, 0.0#)
9278     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9279     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9281     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9282     EndEntity
9283     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9284     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9285     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9289     doc.SketchManager.InsertSketch True
9290     Set feature = NewestFeature()
9291     Remember "0", feature
9292     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9295     doc.ClearSelection2 True
9296     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9297     Remember "1", feature
9298     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9301     doc.ClearSelection2 True
9302     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9303     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9304     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
9339     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9344     doc.ClearSelection2 True
9345     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9346     Set feature = BreakCornerFeature(0.003#)
9347     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9355     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9358     doc.ClearSelection2 True
9359     StartSketch "XY", Nothing, 0.0#
9360     p = LocalPoint(0.0#, 0.0#, 0.0#)
9361     q = LocalPoint(0.1#, 0.06#, 0.0#)
9362     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9363     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9365     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9366     EndEntity
9367     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9368     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9369     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9373     doc.SketchManager.InsertSketch True
9374     Set feature = NewestFeature()
9375     Remember "0", feature
9376     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9379     doc.ClearSelection2 True
9380     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9381     Remember "1", feature
9382     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9385     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9387     doc.ClearSelection2 True
9388     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9389     Set feature = BreakCornerFeature(0.005#)
9390     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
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
9425     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9430     doc.ClearSelection2 True
9431     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9432     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9433     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9434     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9435     Set feature = BreakCornerFeature(0.003#)
9436     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9445     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9448     doc.ClearSelection2 True
9449     StartSketch "XY", Nothing, 0.0#
9450     p = LocalPoint(0.0#, 0.0#, 0.0#)
9451     q = LocalPoint(0.1#, 0.06#, 0.0#)
9452     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9453     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9455     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9456     EndEntity
9457     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9458     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9459     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9461     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9463     doc.SketchManager.InsertSketch True
9464     Set feature = NewestFeature()
9465     Remember "0", feature
9466     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9469     doc.ClearSelection2 True
9470     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9471     Remember "1", feature
9472     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9475     doc.ClearSelection2 True
9476     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9477     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9479     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9480     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9491     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9494     doc.ClearSelection2 True
9495     StartSketch "XY", Nothing, 0.0#
9496     p = LocalPoint(0.0#, 0.0#, 0.0#)
9497     q = LocalPoint(0.1#, 0.06#, 0.0#)
9498     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9499     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9501     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9502     EndEntity
9503     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9504     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9505     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9507     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9509     doc.SketchManager.InsertSketch True
9510     Set feature = NewestFeature()
9511     Remember "0", feature
9512     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9515     doc.ClearSelection2 True
9516     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9517     Remember "1", feature
9518     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9521     doc.ClearSelection2 True
9522     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9523     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9525     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9526     Remember "hole", feature
9527     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9530     doc.ClearSelection2 True
9531     Set axis1 = WorldAxis(1, 0, 0)
9532     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9534     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9536     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9538     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9539     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9541     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9543     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9544     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9555     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9558     doc.ClearSelection2 True
9559     StartSketch "XY", Nothing, 0.0#
9560     p = LocalPoint(0.0#, 0.0#, 0.0#)
9561     q = LocalPoint(0.1#, 0.06#, 0.0#)
9562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9563     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9565     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9566     EndEntity
9567     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9568     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9569     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9571     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9573     doc.SketchManager.InsertSketch True
9574     Set feature = NewestFeature()
9575     Remember "0", feature
9576     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9579     doc.ClearSelection2 True
9580     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9581     Remember "1", feature
9582     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9585     doc.ClearSelection2 True
9586     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9587     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9589     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9590     Remember "hole", feature
9591     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9594     doc.ClearSelection2 True
9595     Set axis1 = WorldAxis(1, 0, 0)
9596     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9600     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9602     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9603     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9605     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9607     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9608     Remember "pattern", feature
9609     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9612     doc.ClearSelection2 True
9613     Set feature = ReferencePlane("YZ", 0.05#)
9614     Remember "4", feature
9615     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9618     doc.ClearSelection2 True
9619     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9621     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9623     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9624     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9626     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9627     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9629     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9631     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9632     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9643     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9646     doc.ClearSelection2 True
9647     StartSketch "XY", Nothing, 0.0#
9648     p = LocalPoint(0.0#, 0.0#, 0.0#)
9649     q = LocalPoint(0.1#, 0.06#, 0.0#)
9650     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9651     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9653     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9654     EndEntity
9655     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9656     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9657     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9661     doc.SketchManager.InsertSketch True
9662     Set feature = NewestFeature()
9663     Remember "0", feature
9664     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9667     doc.ClearSelection2 True
9668     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9669     Remember "1", feature
9670     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9673     doc.ClearSelection2 True
9674     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9675     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9677     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9678     Remember "hole", feature
9679     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9682     doc.ClearSelection2 True
9683     Set axis1 = WorldAxis(1, 0, 0)
9684     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9686     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9688     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9690     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9691     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9693     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9695     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9696     Remember "pattern", feature
9697     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9700     doc.ClearSelection2 True
9701     Set feature = ReferencePlane("YZ", 0.05#)
9702     Remember "4", feature
9703     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9706     doc.ClearSelection2 True
9707     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9709     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9711     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9712     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9714     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9715     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9717     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9719     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9720     Remember "5", feature
9721     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9724     doc.ClearSelection2 True
9725     Set feature = FoldedFlatPattern()
9726     Remember "6", feature
End Sub

Private Sub Build74()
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
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9751     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9754     doc.ClearSelection2 True
9755     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9756     Set feature = InsertComponent("P01a", "block", transform, True)
9757     Remember "0", feature
9758     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9761     doc.ClearSelection2 True
9762     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9763     Set feature = InsertComponent("P02a", "ring", transform, False)
9764     Remember "1", feature
9765     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9768     doc.ClearSelection2 True
9769     Set feature = components("block")
9770     Ground feature, False
9771     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9777     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9780     doc.ClearSelection2 True
9781     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9782     Set feature = InsertComponent("P01a", "block", transform, True)
9783     Remember "0", feature
9784     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9787     doc.ClearSelection2 True
9788     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9789     Set feature = InsertComponent("P02a", "ring", transform, False)
9790     Remember "1", feature
9791     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9794     doc.ClearSelection2 True
9795     Set feature = components("ring")
9796     Ground feature, True
9797     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9803     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9806     doc.ClearSelection2 True
9807     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9808     Set feature = InsertComponent("P01a", "block", transform, True)
9809     Remember "0", feature
9810     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9813     doc.ClearSelection2 True
9814     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9815     Set feature = InsertComponent("P02a", "ring", transform, False)
9816     Remember "1", feature
9817     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9820     doc.ClearSelection2 True
9821     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9823     feature.Visible = 0
9824     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9830     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9833     doc.ClearSelection2 True
9834     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9835     Set feature = InsertComponent("P01a", "block", transform, True)
9836     Remember "0", feature
9837     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9840     doc.ClearSelection2 True
9841     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9842     Set feature = InsertComponent("P02a", "ring", transform, False)
9843     Remember "1", feature
9844     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9847     doc.ClearSelection2 True
9848     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9850     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9851     Remember "2", feature
End Sub

Private Sub Build79()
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
9871     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9874     doc.ClearSelection2 True
9875     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9877     doc.ClearSelection2 True
9878     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9879     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9880     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9881     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9887     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9890     doc.ClearSelection2 True
9891     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9892     Set feature = InsertComponent("P01a", "block", transform, True)
9893     Remember "0", feature
9894     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9897     doc.ClearSelection2 True
9898     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9899     Set feature = InsertComponent("P02a", "ring", transform, False)
9900     Remember "1", feature
9901     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9904     doc.ClearSelection2 True
9905     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9907     doc.ClearSelection2 True
9908     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9909     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9910     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9911     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9917     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9920     doc.ClearSelection2 True
9921     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9922     Set feature = InsertComponent("P01a", "block", transform, True)
9923     Remember "0", feature
9924     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9927     doc.ClearSelection2 True
9928     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9929     Set feature = InsertComponent("P02a", "ring", transform, False)
9930     Remember "1", feature
9931     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9934     doc.ClearSelection2 True
9935     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9937     doc.ClearSelection2 True
9938     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9939     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9940     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9941     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9947     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9950     doc.ClearSelection2 True
9951     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9952     Set feature = InsertComponent("P01a", "block", transform, True)
9953     Remember "0", feature
9954     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9957     doc.ClearSelection2 True
9958     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9959     Set feature = InsertComponent("P02a", "ring", transform, False)
9960     Remember "1", feature
9961     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9964     doc.ClearSelection2 True
9965     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9967     doc.ClearSelection2 True
9968     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9969     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9970     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9971     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9977     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9980     doc.ClearSelection2 True
9981     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9982     Set feature = InsertComponent("P01a", "block", transform, True)
9983     Remember "0", feature
9984     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9987     doc.ClearSelection2 True
9988     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9989     Set feature = InsertComponent("P02a", "ring", transform, False)
9990     Remember "1", feature
9991     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9994     doc.ClearSelection2 True
9995     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9997     doc.ClearSelection2 True
9998     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9999     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10000     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10001     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10007     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10010     doc.ClearSelection2 True
10011     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10012     Set feature = InsertComponent("P01a", "block", transform, True)
10013     Remember "0", feature
10014     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10017     doc.ClearSelection2 True
10018     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10019     Set feature = InsertComponent("P02a", "ring", transform, False)
10020     Remember "1", feature
10021     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10024     doc.ClearSelection2 True
10025     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10027     doc.ClearSelection2 True
10028     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10029     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10030     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10031     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10037     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10040     doc.ClearSelection2 True
10041     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10042     Set feature = InsertComponent("P03a", "P03a", transform, True)
10043     Remember "0", feature
10044     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10047     doc.ClearSelection2 True
10048     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10049     Set feature = InsertComponent("P16a", "P16a", transform, False)
10050     Remember "1", feature
10051     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10054     doc.ClearSelection2 True
10055     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10057     doc.ClearSelection2 True
10058     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10059     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10060     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10061     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10063     doc.ClearSelection2 True
10064     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10065     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10066     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10067     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10073     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10076     doc.ClearSelection2 True
10077     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10078     Set feature = InsertComponent("P03a", "P03a", transform, True)
10079     Remember "0", feature
10080     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10083     doc.ClearSelection2 True
10084     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10085     Set feature = InsertComponent("P16a", "P16a", transform, False)
10086     Remember "1", feature
10087     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10090     doc.ClearSelection2 True
10091     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10093     doc.ClearSelection2 True
10094     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10095     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10096     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10097     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10099     doc.ClearSelection2 True
10100     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10101     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10102     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10103     Remember "2", feature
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
10115     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10118     doc.ClearSelection2 True
10119     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10120     Set feature = InsertComponent("P01a", "P01a", transform, True)
10121     Remember "0", feature
10122     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10125     doc.ClearSelection2 True
10126     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10127     Set feature = InsertComponent("P16a", "P16a", transform, False)
10128     Remember "1", feature
10129     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10132     doc.ClearSelection2 True
10133     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10134     tangentTry = 0
10135     tangentAlign = 1
10136     tangentLog = ""
10137     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10139         doc.ClearSelection2 True
10140         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10141         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10142         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10143         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10144         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10145         If tangentOk Then Exit Do
10146         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10147         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10149         doc.EditUndo2 1
10150         tangentAlign = 1 - tangentAlign
10151         tangentTry = tangentTry + 1
    Loop
10153     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10154     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10155     Remember "2", feature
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
10167     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10170     doc.ClearSelection2 True
10171     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10172     Set feature = InsertComponent("P01a", "P01a", transform, True)
10173     Remember "0", feature
10174     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10177     doc.ClearSelection2 True
10178     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10179     Set feature = InsertComponent("P16a", "P16a", transform, False)
10180     Remember "1", feature
10181     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10184     doc.ClearSelection2 True
10185     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10186     tangentTry = 0
10187     tangentAlign = 0
10188     tangentLog = ""
10189     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10191         doc.ClearSelection2 True
10192         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10193         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10194         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10195         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10196         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10197         If tangentOk Then Exit Do
10198         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10199         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10201         doc.EditUndo2 1
10202         tangentAlign = 1 - tangentAlign
10203         tangentTry = tangentTry + 1
    Loop
10205     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10206     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10207     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10216     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10219     doc.ClearSelection2 True
10220     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10221     Set feature = InsertComponent("P01a", "block", transform, True)
10222     Remember "0", feature
10223     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10226     doc.ClearSelection2 True
10227     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10228     Set feature = InsertComponent("P02a", "ring", transform, False)
10229     Remember "1", feature
10230     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10233     doc.ClearSelection2 True
10234     Set axis1 = WorldAxis(1, 0, 0)
10235     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10237     doc.ClearSelection2 True
10238     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10240     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10242     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10244     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10246     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10248     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10250     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10251     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10260     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10263     doc.ClearSelection2 True
10264     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10265     Set feature = InsertComponent("P01a", "block", transform, True)
10266     Remember "0", feature
10267     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10270     doc.ClearSelection2 True
10271     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10272     Set feature = InsertComponent("P02a", "ring", transform, False)
10273     Remember "1", feature
10274     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10277     doc.ClearSelection2 True
10278     Set axis1 = WorldAxis(1, 0, 0)
10279     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10281     doc.ClearSelection2 True
10282     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10284     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10286     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10288     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10290     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10292     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10294     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10295     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10301     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10304     doc.ClearSelection2 True
10305     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10306     Set feature = InsertComponent("P01a", "block", transform, True)
10307     Remember "0", feature
10308     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10311     doc.ClearSelection2 True
10312     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10313     Set feature = InsertComponent("P02a", "ring", transform, False)
10314     Remember "1", feature
10315     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10318     doc.ClearSelection2 True
10319     AddConfigurationState "second", Array("ring"), "master"
10320     Set feature = lastFeature
10321     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10327     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10330     doc.ClearSelection2 True
10331     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10332     Set feature = InsertComponent("P01a", "block", transform, True)
10333     Remember "0", feature
10334     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10337     doc.ClearSelection2 True
10338     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10339     Set feature = InsertComponent("P02a", "ring", transform, False)
10340     Remember "1", feature
10341     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10344     doc.ClearSelection2 True
10345     AddConfigurationState "second", Array("ring"), "second"
10346     Set feature = lastFeature
10347     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10353     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10356     doc.ClearSelection2 True
10357     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10358     Set feature = InsertComponent("P01a", "block", transform, True)
10359     Remember "0", feature
10360     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10363     doc.ClearSelection2 True
10364     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10365     Set feature = InsertComponent("P02a", "ring", transform, False)
10366     Remember "1", feature
10367     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10370     doc.ClearSelection2 True
10371     AddDisplayStateState "View1", Array("ring"), "Default"
10372     Set feature = lastFeature
10373     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10379     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10382     doc.ClearSelection2 True
10383     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10384     Set feature = InsertComponent("P01a", "block", transform, True)
10385     Remember "0", feature
10386     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10389     doc.ClearSelection2 True
10390     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10391     Set feature = InsertComponent("P02a", "ring", transform, False)
10392     Remember "1", feature
10393     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10396     doc.ClearSelection2 True
10397     AddDisplayStateState "View1", Array("ring"), "View1"
10398     Set feature = lastFeature
10399     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10406     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10409     doc.ClearSelection2 True
10410     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10411     Set feature = InsertComponent("P01a", "block", transform, True)
10412     Remember "0", feature
10413     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10416     doc.ClearSelection2 True
10417     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10418     Set feature = InsertComponent("P02a", "ring", transform, False)
10419     Remember "1", feature
10420     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10423     doc.ClearSelection2 True
10424     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10426     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10428     doc.GraphicsRedraw2
10429     Set feature = lastFeature
10430     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10437     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10440     doc.ClearSelection2 True
10441     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10442     Set feature = InsertComponent("P01a", "block", transform, True)
10443     Remember "0", feature
10444     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10447     doc.ClearSelection2 True
10448     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10449     Set feature = InsertComponent("P02a", "ring", transform, False)
10450     Remember "1", feature
10451     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10454     doc.ClearSelection2 True
10455     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10457     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10459     doc.GraphicsRedraw2
10460     Set feature = lastFeature
10461     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10468     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10471     doc.ClearSelection2 True
10472     StartSketch "XZ", Nothing, 0.0#
10473     p = LocalPoint(0.0#, 0.0#, 0.0#)
10474     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10475     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10477     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10478     EndEntity
10479     Require segment, "Sketch entity creation failed"
10480     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10482     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10484     doc.SketchManager.InsertSketch True
10485     Set feature = NewestFeature()
10486     Remember "axis_circle", feature
10487     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10490     doc.ClearSelection2 True
10491     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10492     Remember "curve", feature
10493     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10496     doc.ClearSelection2 True
10497     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10498     Remember "profile_plane", feature
10499     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10502     doc.ClearSelection2 True
10503     StartSketchOnFeature Ref("profile_plane")
10504     VerifyProfilePlane
10505     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10506     ProfileCentre p
10507     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10508     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10510     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10511     EndEntity
10512     Require segment, "Sketch entity creation failed"
10513     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10514     PierceCircle segment, Ref("curve")
10515     profileCircleRadius = 0.001#
10516     DiagCircleCentre segment
10517     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10519     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10521     doc.SketchManager.InsertSketch True
10522     Set feature = NewestFeature()
10523     Remember "profile", feature
10524     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10527     doc.ClearSelection2 True
10528     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10529     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10536     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10539     doc.ClearSelection2 True
10540     StartSketch "XZ", Nothing, 0.0#
10541     p = LocalPoint(0.0#, 0.0#, 0.0#)
10542     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10543     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10545     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10546     EndEntity
10547     Require segment, "Sketch entity creation failed"
10548     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10550     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10552     doc.SketchManager.InsertSketch True
10553     Set feature = NewestFeature()
10554     Remember "axis_circle", feature
10555     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10558     doc.ClearSelection2 True
10559     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10560     Remember "curve", feature
10561     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10564     doc.ClearSelection2 True
10565     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10566     Remember "profile_plane", feature
10567     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10570     doc.ClearSelection2 True
10571     StartSketchOnFeature Ref("profile_plane")
10572     VerifyProfilePlane
10573     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10574     ProfileCentre p
10575     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10576     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10578     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10579     EndEntity
10580     Require segment, "Sketch entity creation failed"
10581     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10582     PierceCircle segment, Ref("curve")
10583     profileCircleRadius = 0.001#
10584     DiagCircleCentre segment
10585     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10589     doc.SketchManager.InsertSketch True
10590     Set feature = NewestFeature()
10591     Remember "profile", feature
10592     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10595     doc.ClearSelection2 True
10596     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10597     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10604     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10607     doc.ClearSelection2 True
10608     StartSketch "XZ", Nothing, 0.0#
10609     p = LocalPoint(0.0#, 0.0#, 0.0#)
10610     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10611     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10613     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10614     EndEntity
10615     Require segment, "Sketch entity creation failed"
10616     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10618     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10620     doc.SketchManager.InsertSketch True
10621     Set feature = NewestFeature()
10622     Remember "axis_circle", feature
10623     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10626     doc.ClearSelection2 True
10627     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10628     Remember "curve", feature
10629     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10632     doc.ClearSelection2 True
10633     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10634     Remember "profile_plane", feature
10635     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10638     doc.ClearSelection2 True
10639     StartSketchOnFeature Ref("profile_plane")
10640     VerifyProfilePlane
10641     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10642     ProfileCentre p
10643     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10644     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10646     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10647     EndEntity
10648     Require segment, "Sketch entity creation failed"
10649     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10650     PierceCircle segment, Ref("curve")
10651     profileCircleRadius = 0.001#
10652     DiagCircleCentre segment
10653     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10657     doc.SketchManager.InsertSketch True
10658     Set feature = NewestFeature()
10659     Remember "profile", feature
10660     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10663     doc.ClearSelection2 True
10664     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10665     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10672     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10675     doc.ClearSelection2 True
10676     StartSketch "XZ", Nothing, 0.0#
10677     p = LocalPoint(0.0#, 0.0#, 0.0#)
10678     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10679     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10681     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10682     EndEntity
10683     Require segment, "Sketch entity creation failed"
10684     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10686     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10688     doc.SketchManager.InsertSketch True
10689     Set feature = NewestFeature()
10690     Remember "axis_circle", feature
10691     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10694     doc.ClearSelection2 True
10695     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10696     Remember "curve", feature
10697     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10700     doc.ClearSelection2 True
10701     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10702     Remember "profile_plane", feature
10703     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10706     doc.ClearSelection2 True
10707     StartSketchOnFeature Ref("profile_plane")
10708     VerifyProfilePlane
10709     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10710     ProfileCentre p
10711     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10712     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10714     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10715     EndEntity
10716     Require segment, "Sketch entity creation failed"
10717     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10718     PierceCircle segment, Ref("curve")
10719     profileCircleRadius = 0.001#
10720     DiagCircleCentre segment
10721     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10725     doc.SketchManager.InsertSketch True
10726     Set feature = NewestFeature()
10727     Remember "profile", feature
10728     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10731     doc.ClearSelection2 True
10732     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10733     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10740     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10743     doc.ClearSelection2 True
10744     StartSketch "XZ", Nothing, 0.0#
10745     p = LocalPoint(0.0#, 0.0#, 0.0#)
10746     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10747     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10749     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10750     EndEntity
10751     Require segment, "Sketch entity creation failed"
10752     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10754     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10756     doc.SketchManager.InsertSketch True
10757     Set feature = NewestFeature()
10758     Remember "axis_circle", feature
10759     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10762     doc.ClearSelection2 True
10763     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10764     Remember "curve", feature
10765     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10768     doc.ClearSelection2 True
10769     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10770     Remember "profile_plane", feature
10771     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10774     doc.ClearSelection2 True
10775     StartSketchOnFeature Ref("profile_plane")
10776     VerifyProfilePlane
10777     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10778     ProfileCentre p
10779     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10780     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10782     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10783     EndEntity
10784     Require segment, "Sketch entity creation failed"
10785     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10786     PierceCircle segment, Ref("curve")
10787     profileCircleRadius = 0.001#
10788     DiagCircleCentre segment
10789     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10791     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10793     doc.SketchManager.InsertSketch True
10794     Set feature = NewestFeature()
10795     Remember "profile", feature
10796     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10799     doc.ClearSelection2 True
10800     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10801     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10808     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10811     doc.ClearSelection2 True
10812     StartSketch "XZ", Nothing, 0.0#
10813     p = LocalPoint(0.0#, 0.0#, 0.0#)
10814     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10815     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10817     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10818     EndEntity
10819     Require segment, "Sketch entity creation failed"
10820     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10824     doc.SketchManager.InsertSketch True
10825     Set feature = NewestFeature()
10826     Remember "axis_circle", feature
10827     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10830     doc.ClearSelection2 True
10831     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10832     Remember "curve", feature
10833     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10836     doc.ClearSelection2 True
10837     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10838     Remember "profile_plane", feature
10839     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10842     doc.ClearSelection2 True
10843     StartSketchOnFeature Ref("profile_plane")
10844     VerifyProfilePlane
10845     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10846     ProfileCentre p
10847     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10848     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10850     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10851     EndEntity
10852     Require segment, "Sketch entity creation failed"
10853     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10854     PierceCircle segment, Ref("curve")
10855     profileCircleRadius = 0.001#
10856     DiagCircleCentre segment
10857     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10859     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10861     doc.SketchManager.InsertSketch True
10862     Set feature = NewestFeature()
10863     Remember "profile", feature
10864     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10867     doc.ClearSelection2 True
10868     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10869     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10876     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10879     doc.ClearSelection2 True
10880     StartSketch "XZ", Nothing, 0.0#
10881     p = LocalPoint(0.0#, 0.0#, 0.0#)
10882     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10883     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10885     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10886     EndEntity
10887     Require segment, "Sketch entity creation failed"
10888     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10890     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10892     doc.SketchManager.InsertSketch True
10893     Set feature = NewestFeature()
10894     Remember "axis_circle", feature
10895     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10898     doc.ClearSelection2 True
10899     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10900     Remember "curve", feature
10901     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10904     doc.ClearSelection2 True
10905     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10906     Remember "profile_plane", feature
10907     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10910     doc.ClearSelection2 True
10911     StartSketchOnFeature Ref("profile_plane")
10912     VerifyProfilePlane
10913     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10914     ProfileCentre p
10915     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10916     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10918     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10919     EndEntity
10920     Require segment, "Sketch entity creation failed"
10921     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10922     PierceCircle segment, Ref("curve")
10923     profileCircleRadius = 0.001#
10924     DiagCircleCentre segment
10925     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10927     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10929     doc.SketchManager.InsertSketch True
10930     Set feature = NewestFeature()
10931     Remember "profile", feature
10932     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10935     doc.ClearSelection2 True
10936     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10937     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10944     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10947     doc.ClearSelection2 True
10948     StartSketch "XZ", Nothing, 0.0#
10949     p = LocalPoint(0.0#, 0.0#, 0.0#)
10950     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10951     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10953     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10954     EndEntity
10955     Require segment, "Sketch entity creation failed"
10956     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10960     doc.SketchManager.InsertSketch True
10961     Set feature = NewestFeature()
10962     Remember "axis_circle", feature
10963     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10966     doc.ClearSelection2 True
10967     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10968     Remember "curve", feature
10969     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10972     doc.ClearSelection2 True
10973     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10974     Remember "profile_plane", feature
10975     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10978     doc.ClearSelection2 True
10979     StartSketchOnFeature Ref("profile_plane")
10980     VerifyProfilePlane
10981     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10982     ProfileCentre p
10983     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10984     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10986     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10987     EndEntity
10988     Require segment, "Sketch entity creation failed"
10989     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10990     PierceCircle segment, Ref("curve")
10991     profileCircleRadius = 0.001#
10992     DiagCircleCentre segment
10993     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10995     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10997     doc.SketchManager.InsertSketch True
10998     Set feature = NewestFeature()
10999     Remember "profile", feature
11000     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11003     doc.ClearSelection2 True
11004     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11005     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11014     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11017     doc.ClearSelection2 True
11018     StartSketch "XZ", Nothing, 0.0#
11019     p = LocalPoint(0.0#, 0.0#, 0.0#)
11020     q = LocalPoint(0.04#, 0.0#, 0.0#)
11021     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11022     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11024     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11025     EndEntity
11026     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11028     segment.ConstructionGeometry = False
11029     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11030     p = LocalPoint(0.04#, 0.0#, 0.0#)
11031     q = LocalPoint(0.04#, 0.0#, 0.005#)
11032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11033     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11035     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11036     EndEntity
11037     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11039     segment.ConstructionGeometry = False
11040     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11041     p = LocalPoint(0.04#, 0.0#, 0.005#)
11042     q = LocalPoint(0.005#, 0.0#, 0.005#)
11043     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11044     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11046     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11047     EndEntity
11048     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11050     segment.ConstructionGeometry = False
11051     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11052     p = LocalPoint(0.005#, 0.0#, 0.005#)
11053     q = LocalPoint(0.005#, 0.0#, 0.03#)
11054     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11055     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11057     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11058     EndEntity
11059     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11061     segment.ConstructionGeometry = False
11062     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11063     p = LocalPoint(0.005#, 0.0#, 0.03#)
11064     q = LocalPoint(0.0#, 0.0#, 0.03#)
11065     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11066     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11068     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11069     EndEntity
11070     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11072     segment.ConstructionGeometry = False
11073     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11074     p = LocalPoint(0.0#, 0.0#, 0.03#)
11075     q = LocalPoint(0.0#, 0.0#, 0.0#)
11076     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11077     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11079     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11080     EndEntity
11081     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11083     segment.ConstructionGeometry = False
11084     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11086     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11088     doc.SketchManager.InsertSketch True
11089     Set feature = NewestFeature()
11090     Remember "0", feature
11091     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11094     doc.ClearSelection2 True
11095     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11097     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11099     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11100     Remember "1", feature
11101     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11104     doc.ClearSelection2 True
11105     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11106     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11108     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11109     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
11114     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11117     doc.ClearSelection2 True
11118     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11119     Set feature = doc
11120     Remember "0", feature
End Sub
