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
3518     IsFilletCandidate = (itemName = "fillet3-edge-only-var-flag" Or itemName = "fillet3-edge-zero-arrays" Or itemName = "fillet3-control-points-mark256" Or itemName = "createfeature-vertex-radii")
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

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
3629     If Len(steps) > 0 Then steps = steps & " "
3630     If Err.Number <> 0 Then
3631         steps = steps & label & "=ERR"
    Else
3633         steps = steps & label & "=ok"
    End If
3635     Err.Clear
End Sub

Private Function FilletCreateFeatureRoute(ByVal edge As Object, ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 14 candidate createfeature-vertex-radii (the Python twin's variable_fillet_createfeature): CreateDefinition(swFmFillet), Initialize(VariableRadius),
    ' Edges, SetRadius on the two end VERTICES, then IFeatureManager.CreateFeature. Never ModifyDefinition, never AccessSelections; never fatal.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, steps As String, count As Long, ok As Boolean
    Dim radius0 As Double, radius1 As Double, created As Object
3643     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3645     doc.ClearSelection2 True
3646     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3648     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3649     If Err.Number <> 0 Or filletData Is Nothing Then
3650         NoteAdd "def=none " & Left$(Err.Description, 40)
3651         Err.Clear
3652         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3655     ok = filletData.Initialize(swFeatureFilletType_VariableRadius)
3656     If Err.Number = 0 Then
3657         steps = "init=" & IIf(ok, "T", "F")
    Else
3659         steps = "init=ERR"
    End If
3661     Err.Clear
    stepLabel = currentIdentity & ": IsMultipleRadius"
3663     filletData.IsMultipleRadius = True
3664     FilletStepNote steps, "mr"
    stepLabel = currentIdentity & ": DefaultRadius"
3666     filletData.DefaultRadius = startRadius
3667     FilletStepNote steps, "dr"
3668     Set edgeArray(0) = edge
3669     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3671     filletData.Edges = edgeList
3672     FilletStepNote steps, "edges"
3673     count = -9
    stepLabel = currentIdentity & ": FilletItemsCount"
3675     count = filletData.FilletItemsCount
3676     steps = steps & " n=" & CStr(count)
3677     Err.Clear
    stepLabel = currentIdentity & ": SetRadius"
3679     filletData.SetRadius vertex0, startRadius
3680     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
3682     filletData.SetRadius vertex1, endRadius
3683     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
3685     radius0 = filletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
3687     radius1 = filletData.GetRadius(vertex1) * 1000#
3688     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
3689     Err.Clear
3690     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3692     Set created = doc.FeatureManager.CreateFeature(filletData)
3693     If Err.Number <> 0 Then
3694         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
3695         Err.Clear
3696         Exit Function
    End If
3698     Set FilletCreateFeatureRoute = created
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 14 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): three FeatureFillet3 calls (edge alone with the
    ' VarRadiusType bit, edge alone with placeholder arrays, edge plus its end vertices as control points at mark 256) and one CreateFeature route.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long, i As Long
    Dim startRadius As Double, endRadius As Double, chosen As String, beforeName As String, returnText As String
    Dim zeroArray(0) As Double, zero As Variant
3708     chosen = probeCandidate
3709     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3710     options = 1 Or 4 Or 64 Or 128
3711     If chosen = "fillet3-edge-zero-arrays" Then options = 1 Or 64 Or 128 Or straight
3712     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3713     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3715     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3717     Set vertices(1) = edge.GetEndVertex()
3718     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3719     beforeName = NewestName()
3720     returnText = "none"
3721     If chosen = "createfeature-vertex-radii" Then
3722         Set feature = FilletCreateFeatureRoute(edge, vertices(0), vertices(1), startRadius, endRadius)
    Else
    stepLabel = currentIdentity & ": ClearSelection2"
3725         doc.ClearSelection2 True
3726         Pick edge, False, 1
3727         If chosen = "fillet3-control-points-mark256" Then
3728             For i = 0 To 1
3729                 Pick vertices(i), True, 256
            Next i
        End If
3732         NoteAdd "before call " & SelectionDetail()
3733         zeroArray(0) = 0#
3734         zero = zeroArray
3735         Select Case chosen
            Case "fillet3-edge-only-var-flag"
    stepLabel = currentIdentity & ": FeatureFillet3"
3738                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, startRadius, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
            Case "fillet3-edge-zero-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
3741                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, startRadius, 0#, 1, 0, 0, radii, zero, zero, zero, zero, zero, zero)
            Case "fillet3-control-points-mark256"
    stepLabel = currentIdentity & ": FeatureFillet3"
3744                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, startRadius, 0#, 1, 0, 0, radii, zero, zero, zero, radii, zero, zero)
            Case Else
3746                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
3749     If Not feature Is Nothing Then returnText = "feature"
3750     NoteAdd "ret=" & returnText
3751     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3753         Set newest = NewestFeature()
3754         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3756             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3758                 NoteAdd "newest=" & newest.Name
3759                 Set feature = newest
            End If
        End If
    End If
3763     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3767     If value Then
3768         YesNo = "True"
    Else
3770         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3779     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3781     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3783     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3784     If selected Or after = before + 1 Then
3785         If Not selected Then
3786             RecordMitigation "feature-select2-false-but-selected", True, True
3787             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3789         Exit Sub
    End If
3791     If Len(byNameType) > 0 Then
3792         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3794         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3796         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3797             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3798             Exit Sub
        End If
    End If
3801     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3807     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3808     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3810         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3812         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3814         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3815         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3816         If grew = 1 Then
3817             If i > 0 Then
3818                 RecordMitigation "start-point-select-type", True, True
3819                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3821             SelectStartPoint = CStr(kinds(i))
3822             Exit Function
        End If
    Next i
3825     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3831     If candidate Is Nothing Then
3832         Set made = NewestFeature()
    Else
3834         Set made = candidate
    End If
3836     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3838     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3840     shown = made.Name
3841     For Each piece In Split(LCase$(wanted), "|")
3842         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3844     If shown = beforeName Or Not found Then
3845         stepLabel = currentIdentity & ": " & apiName
3846         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3848     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3853     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3855     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3859     If returned Then Exit Sub
3860     RecordMitigation "variable-helix-call-returned-false", False, True
3861     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3869     Set helixData = helix.GetDefinition()
3870     If helixData Is Nothing Then
3871         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3872         Exit Sub
    End If
3874     pitchCount = "n/a"
3875     If wantVariable Then
3876         pitchCount = "unreadable"
3877         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3879         pitchCount = CStr(helixData.PitchCount)
3880         If Err.Number <> 0 Then pitchCount = "unreadable"
3881         Err.Clear
3882         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3885     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3887     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3892     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3893     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3895         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3897     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3899         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3901     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3903         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3905     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3906     If wantVariable And IsNumeric(pitchCount) Then
3907         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3909     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3916     doc.ClearSelection2 True
3917     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3918     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3920     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3921     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3922     HelixReadBack made, expected, label, False, 0
3923     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
3932     chosen = probeCandidate
3933     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
3934     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
3936     doc.ClearSelection2 True
3937     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3939         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3941         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
3943         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3945     beforeName = NewestName()
3946     probeNote = ""
3947     NoteAdd chosen & ": Helixdef " & CStr(defined)
3948     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
3949     If Len(returns) > 0 Then returns = returns & " "
3950     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
3951     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
3953         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
3955         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
3957     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3958         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3959         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
3961     NoteAdd returns
3962     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
3963     editing = "?"
3964     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3966     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
3967     Err.Clear
3968     On Error GoTo 0
3969     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3971     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3972     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
3973     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3974     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3975     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
3980     If failed Then
3981         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
3983         HelixReturnText = "-"
    ElseIf CBool(returned) Then
3985         HelixReturnText = "T"
    Else
3987         HelixReturnText = "F"
3988         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
3994     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3996     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
3997     failed = (Err.Number <> 0)
3998     Err.Clear
3999     On Error GoTo 0
4000     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4005     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4007     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4008     failed = (Err.Number <> 0)
4009     Err.Clear
4010     On Error GoTo 0
4011     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4016     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4018     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4019     failed = (Err.Number <> 0)
4020     Err.Clear
4021     On Error GoTo 0
4022     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4027     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4029     returned = doc.ForceRebuild3(True)
4030     failed = (Err.Number <> 0)
4031     Err.Clear
4032     On Error GoTo 0
4033     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4038     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4047     Set reference = curveFeature.GetSpecificFeature2()
4048     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4050     Set firstEdge = reference.GetFirstSegment()
4051     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4053     Set curveObject = firstEdge.GetCurve()
4054     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4056     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4058     values = curveObject.Evaluate2(startParameter, 1)
4059     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4060     first = LBound(values)
4061     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4062     For i = 0 To 2
4063         helixStart(i) = CDbl(values(first + i))
4064         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4066     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4067     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4068     For i = 0 To 2
4069         helixTangent(i) = helixTangent(i) / length
    Next i
4071     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4078     Set reference = curveFeature.GetSpecificFeature2()
4079     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4081     Set edge = reference.GetFirstSegment()
4082     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4083     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4085         count = reference.GetSegmentCount()
4086         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4088             Set edge = reference.GetNextSegment()
4089             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4092     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4099     helixEndKnown = False
4100     On Error GoTo Unavailable
4101     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4103     Set curveObject = lastEdge.GetCurve()
4104     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4106     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4108     values = curveObject.Evaluate2(endParameter, 1)
4109     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4110     first = LBound(values)
4111     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4112     For i = 0 To 2
4113         helixEnd(i) = CDbl(values(first + i))
4114         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4116     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4117     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4118     For i = 0 To 2
4119         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4121     helixEndKnown = True
4122     Exit Sub
Unavailable:
4124     helixEndKnown = False
4125     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4132     Set edge = CurveEdge(curveFeature, wantEnd)
4133     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4135         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4138         Set vertex = edge.GetStartVertex()
    End If
4140     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4142     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4144     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4146     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4148     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4150     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4151     If wantEnd Then
4152         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4154         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4162     If PlaneHas("path-by-name") Then
4163         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4165         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4168     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4169     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4171         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4173         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4174         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4177         Set reference = curveFeature.GetSpecificFeature2()
4178         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4180         count = reference.GetSegmentCount()
4181         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4183         Set edge = reference.GetFirstSegment()
4184         For i = 1 To count
4185             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4187             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4189             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4191             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4193             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4196         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4197         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4199         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4208     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4210         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4212     SelectSweepPath curveFeature
4213     If PlaneHas("circular-profile") Then
4214         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4216         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4219         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4220         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4222         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4224         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4226         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4228         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4230         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4232         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4235         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4237     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4238         DiagEndFaces
4239         NoteProbe
    End If
4241     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4247     baseName = itemName
4248     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4249     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4254     PlaneBase = ""
4255     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4256     PlaneBase = probeCandidate
4257     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4262     PlaneHas = False
4263     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4268     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4273     For i = LBound(values) To UBound(values)
4274         If i > LBound(values) Then text = text & ","
4275         text = text & NoteNumber(CDbl(values(i)))
    Next i
4277     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4283     first = LBound(matrix)
4284     scaleFactor = CDbl(matrix(first + 12))
4285     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4286     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4287     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4288     For i = 0 To 2
4289         For j = 0 To 2
4290             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4293     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4297     diagLengthKnown = False
4298     diagLength = 0#
4299     diagEdges = 0
4300     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4301     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4309     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4310     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4311     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4312     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4313     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4314     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4315     text = text & " pierce=" & diagPierceText
4316     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4323     diagLengthKnown = False
4324     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4326     Set reference = curveFeature.GetSpecificFeature2()
4327     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4329     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4331     Set edge = reference.GetFirstSegment()
4332     For i = 1 To edgeCount
4333         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4335         Set curve = edge.GetCurve()
4336         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4338         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4340         total = total + curve.GetLength3(lowParameter, highParameter)
4341         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4343         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4345     diagLength = total * 1000#
4346     diagEdges = edgeCount
4347     diagLengthKnown = True
4348     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4350     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4357     diagCentreText = ""
4358     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4360     Set centrePoint = circleSegment.GetCenterPoint2()
4361     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4363     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4365     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4367     sz = centrePoint.Z
4368     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4370     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4371     If Err.Number <> 0 Then GoTo Finish
4372     If Not MatrixUsable(matrix) Then GoTo Finish
4373     model = MatrixInversePoint(matrix, sx, sy, sz)
4374     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4375     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4377     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4383     diagFacesText = ""
4384     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4386     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4387     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4388     For i = LBound(bodies) To UBound(bodies)
4389         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4391         faces = body.GetFaces()
4392         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4393         For j = LBound(faces) To UBound(faces)
4394             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4396             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4398                 box = face.GetBox()
4399                 If Err.Number = 0 And IsArray(box) Then
4400                     first = LBound(box)
4401                     count = count + 1
4402                     If count <= 3 Then
4403                         If Len(text) > 0 Then text = text & ";"
4404                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4407                 Err.Clear
            End If
4409             Err.Clear
        Next j
    Next i
4412     diagFacesText = text
4413     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4415     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4420     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4427     doc.SketchManager.Insert3DSketch True
4428     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4429     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4431     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4432     EndEntity
4433     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4435     doc.SketchManager.Insert3DSketch True
4436     Set sketchFeature = NewestFeature()
4437     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4439     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4441     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4443     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4445     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4453     DiagReset
4454     CurveStart curveFeature
4455     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4456     note = ""
4457     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4458     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4460     CurveEnd curveFeature
4461     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4462     DiagCurveLength curveFeature
4463     chosen = PlaneBase()
4464     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4466     doc.ClearSelection2 True
4467     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4468     first = swRefPlaneReferenceConstraint_Perpendicular
4469     second = swRefPlaneReferenceConstraint_Coincident
4470     If chosen = "origin-on-curve" Then
4471         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4472         second = 0
4473         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4475         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4477         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4479         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4481     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4482     NoteProbe
4483     summary = SelectionSummary()
4484     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4486     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4487     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4488     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4493     If helixStartKnown Then
4494         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4496         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4504     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4506     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4507     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4508     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4509     first = LBound(matrix)
4510     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4511     If dotValue > 1# Then dotValue = 1#
4512     If dotValue < 0.000000000001 Then
4513         angle = 1.5707963267949
    Else
4515         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4517     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4519     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4520     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4521     NoteProbe
4522     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4525         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4526         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4527         If dotValue > 1# Then dotValue = 1#
4528         If dotValue < 0.000000000001 Then
4529             farAngle = 1.5707963267949
        Else
4531             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4533         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4535         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4536             RecordMitigation "profile-plane-through-curve-end", True, True
4537             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4538             For i = 0 To 2
4539                 helixStart(i) = helixEnd(i)
4540                 helixTangent(i) = helixEndTangent(i)
            Next i
4542             localValues = farValues
4543             angle = farAngle
4544             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4547     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4548     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4554     doc.ClearSelection2 True
4555     sketchPlane = "on_plane"
4556     Require planeFeature, "Profile plane was not built"
4557     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4559     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4561     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4566     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4567     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4568     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4575     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4577         diagPierceText = "off"
4578         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4579         Exit Sub
    End If
4581     diagPierceText = "on"
4582     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4584     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4586     Set centrePoint = circleSegment.GetCenterPoint2()
4587     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4589     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4591     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4593     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4595     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4597     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4598     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4600     doc.SketchAddConstraints "sgATPIERCE"
4601     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4602     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4604     doc.ClearSelection2 True
4605     Exit Sub
Skipped:
4607     reason = Err.Description
4608     On Error Resume Next
4609     RecordMitigation "pierce-relation-skipped", True, True
4610     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4611     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4613     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4617     Select Case index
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
4729     Select Case index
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
4841     Select Case index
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
4853     Select Case index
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
4965     checkFailures = ""
4966     checkReport = ""
4967     Select Case index
        Case 0
4969             ExpectVolume 6000.0#
4970             ExpectBound 0, -1, -10.0#
4971             ExpectBound 1, -1, -15.0#
4972             ExpectBound 2, -1, 0.0#
4973             ExpectBound 0, 1, 10.0#
4974             ExpectBound 1, 1, 15.0#
4975             ExpectBound 2, 1, 10.0#
        Case 1
4977             ExpectVolume 7200.0#
4978             ExpectBound 0, -1, -10.0#
4979             ExpectBound 1, -1, -15.0#
4980             ExpectBound 2, -1, 0.0#
4981             ExpectBound 0, 1, 10.0#
4982             ExpectBound 1, 1, 15.0#
4983             ExpectBound 2, 1, 12.0#
        Case 2
4985             ExpectVolume 62831.85#
4986             ExpectBound 0, -1, -30.0#
4987             ExpectBound 1, -1, -30.0#
4988             ExpectBound 2, -1, 0.0#
4989             ExpectBound 0, 1, 30.0#
4990             ExpectBound 1, 1, 30.0#
4991             ExpectBound 2, 1, 40.0#
        Case 3
4993             ExpectVolume 47123.89#
4994             ExpectBound 2, -1, 0.0#
4995             ExpectBound 2, 1, 40.0#
        Case 4
4997             ExpectVolume 5803.65#
4998             ExpectBound 0, -1, -10.0#
4999             ExpectBound 1, -1, -15.0#
5000             ExpectBound 2, -1, 0.0#
5001             ExpectBound 0, 1, 10.0#
5002             ExpectBound 1, 1, 15.0#
5003             ExpectBound 2, 1, 10.0#
        Case 5
5005             ExpectVolume 5671.7#
5006             ExpectBound 0, -1, -10.0#
5007             ExpectBound 1, -1, -15.0#
5008             ExpectBound 2, -1, 0.0#
5009             ExpectBound 0, 1, 10.0#
5010             ExpectBound 1, 1, 15.0#
5011             ExpectBound 2, 1, 10.0#
        Case 6
5013             ExpectVolume 5991.42#
5014             ExpectBound 0, -1, -10.0#
5015             ExpectBound 1, -1, -15.0#
5016             ExpectBound 2, -1, 0.0#
5017             ExpectBound 0, 1, 10.0#
5018             ExpectBound 1, 1, 15.0#
5019             ExpectBound 2, 1, 10.0#
        Case 7
5021             ExpectVolume 5980.69#
5022             ExpectBound 0, -1, -10.0#
5023             ExpectBound 1, -1, -15.0#
5024             ExpectBound 2, -1, 0.0#
5025             ExpectBound 0, 1, 10.0#
5026             ExpectBound 1, 1, 15.0#
5027             ExpectBound 2, 1, 10.0#
        Case 8
5029             ExpectVolume 5982.83#
5030             ExpectBound 0, -1, -10.0#
5031             ExpectBound 1, -1, -15.0#
5032             ExpectBound 2, -1, 0.0#
5033             ExpectBound 0, 1, 10.0#
5034             ExpectBound 1, 1, 15.0#
5035             ExpectBound 2, 1, 10.0#
        Case 9
5037             ExpectBound 0, -1, -10.0#
5038             ExpectBound 1, -1, -15.0#
5039             ExpectBound 2, -1, 0.0#
5040             ExpectBound 0, 1, 10.0#
5041             ExpectBound 1, 1, 15.0#
5042             ExpectBound 2, 1, 10.0#
        Case 10
5044             ExpectBound 0, -1, -10.0#
5045             ExpectBound 1, -1, -15.0#
5046             ExpectBound 2, -1, 0.0#
5047             ExpectBound 0, 1, 10.0#
5048             ExpectBound 1, 1, 15.0#
5049             ExpectBound 2, 1, 10.0#
        Case 11
5051             ExpectVolume 5990.0#
5052             ExpectBound 0, -1, -10.0#
5053             ExpectBound 1, -1, -15.0#
5054             ExpectBound 2, -1, 0.0#
5055             ExpectBound 0, 1, 10.0#
5056             ExpectBound 1, 1, 15.0#
5057             ExpectBound 2, 1, 10.0#
        Case 12
5059             ExpectVolume 5977.5#
5060             ExpectBound 0, -1, -10.0#
5061             ExpectBound 1, -1, -15.0#
5062             ExpectBound 2, -1, 0.0#
5063             ExpectBound 0, 1, 10.0#
5064             ExpectBound 1, 1, 15.0#
5065             ExpectBound 2, 1, 10.0#
        Case 13
5067             ExpectVolume 5980.0#
5068             ExpectBound 0, -1, -10.0#
5069             ExpectBound 1, -1, -15.0#
5070             ExpectBound 2, -1, 0.0#
5071             ExpectBound 0, 1, 10.0#
5072             ExpectBound 1, 1, 15.0#
5073             ExpectBound 2, 1, 10.0#
        Case 14
5075             ExpectVolume 5980.0#
5076             ExpectBound 0, -1, -10.0#
5077             ExpectBound 1, -1, -15.0#
5078             ExpectBound 2, -1, 0.0#
5079             ExpectBound 0, 1, 10.0#
5080             ExpectBound 1, 1, 15.0#
5081             ExpectBound 2, 1, 10.0#
        Case 15
5083             ExpectVolume 5976.91#
5084             ExpectBound 0, -1, -10.0#
5085             ExpectBound 1, -1, -15.0#
5086             ExpectBound 2, -1, 0.0#
5087             ExpectBound 0, 1, 10.0#
5088             ExpectBound 1, 1, 15.0#
5089             ExpectBound 2, 1, 10.0#
        Case 16
5091             ExpectVolume 5976.91#
5092             ExpectBound 0, -1, -10.0#
5093             ExpectBound 1, -1, -15.0#
5094             ExpectBound 2, -1, 0.0#
5095             ExpectBound 0, 1, 10.0#
5096             ExpectBound 1, 1, 15.0#
5097             ExpectBound 2, 1, 10.0#
        Case 17
5099             ExpectVolume 2098.5#
5100             ExpectBound 0, -1, -10.0#
5101             ExpectBound 1, -1, -15.0#
5102             ExpectBound 2, -1, 0.0#
5103             ExpectBound 0, 1, 10.0#
5104             ExpectBound 1, 1, 15.0#
5105             ExpectBound 2, 1, 10.0#
        Case 18
5107             ExpectVolume 2672.0#
5108             ExpectBound 0, -1, -10.0#
5109             ExpectBound 1, -1, -15.0#
5110             ExpectBound 2, -1, 0.0#
5111             ExpectBound 0, 1, 10.0#
5112             ExpectBound 1, 1, 15.0#
5113             ExpectBound 2, 1, 10.0#
        Case 19
5115             ExpectVolume 11623.01#
5116             ExpectBound 0, -1, 0.0#
5117             ExpectBound 1, -1, 0.0#
5118             ExpectBound 2, -1, 0.0#
5119             ExpectBound 0, 1, 60.0#
5120             ExpectBound 1, 1, 40.0#
5121             ExpectBound 2, 1, 5.0#
        Case 20
5123             ExpectVolume 11497.35#
5124             ExpectBound 0, -1, 0.0#
5125             ExpectBound 1, -1, 0.0#
5126             ExpectBound 2, -1, 0.0#
5127             ExpectBound 0, 1, 60.0#
5128             ExpectBound 1, 1, 40.0#
5129             ExpectBound 2, 1, 5.0#
        Case 21
5131             ExpectVolume 13288.94#
5132             ExpectBound 0, -1, -30.0#
5133             ExpectBound 1, -1, -30.0#
5134             ExpectBound 2, -1, 0.0#
5135             ExpectBound 0, 1, 30.0#
5136             ExpectBound 1, 1, 30.0#
5137             ExpectBound 2, 1, 5.0#
        Case 22
5139             ExpectVolume 13006.19#
5140             ExpectBound 0, -1, -30.0#
5141             ExpectBound 1, -1, -30.0#
5142             ExpectBound 2, -1, 0.0#
5143             ExpectBound 0, 1, 30.0#
5144             ExpectBound 1, 1, 30.0#
5145             ExpectBound 2, 1, 5.0#
        Case 23
5147             ExpectVolume 6250.0#
5148             ExpectBound 0, -1, -10.0#
5149             ExpectBound 1, -1, -20.0#
5150             ExpectBound 2, -1, 0.0#
5151             ExpectBound 0, 1, 10.0#
5152             ExpectBound 1, 1, 20.0#
5153             ExpectBound 2, 1, 10.0#
        Case 24
5155             ExpectVolume 6300.0#
5156             ExpectBound 0, -1, -10.0#
5157             ExpectBound 1, -1, -20.0#
5158             ExpectBound 2, -1, 0.0#
5159             ExpectBound 0, 1, 10.0#
5160             ExpectBound 1, 1, 20.0#
5161             ExpectBound 2, 1, 10.0#
        Case 25
5163             ExpectVolume 825.71#
        Case 26
5165             ExpectVolume 1290.17#
        Case 27
5167             ExpectBound 0, -1, -10.0#
5168             ExpectBound 1, -1, -10.0#
5169             ExpectBound 2, -1, 0.0#
5170             ExpectBound 0, 1, 10.0#
5171             ExpectBound 1, 1, 10.0#
5172             ExpectBound 2, 1, 30.0#
        Case 28
5174             ExpectBound 0, -1, -10.0#
5175             ExpectBound 1, -1, -10.0#
5176             ExpectBound 2, -1, 0.0#
5177             ExpectBound 0, 1, 10.0#
5178             ExpectBound 1, 1, 10.0#
5179             ExpectBound 2, 1, 40.0#
        Case 29
5181             ExpectVolume 6000.0#
5182             ExpectSize 0, 20.0#
5183             ExpectSize 1, 30.0#
5184             ExpectSize 2, 10.0#
        Case 30
5186             ExpectVolume 9375.0#
5187             ExpectSize 0, 25.0#
5188             ExpectSize 1, 30.0#
5189             ExpectSize 2, 12.5#
        Case 31
5191             ExpectVolume 392.7#
5192             ExpectBound 0, -1, -5.0#
5193             ExpectBound 1, -1, -5.0#
5194             ExpectBound 2, -1, 15.0#
5195             ExpectBound 0, 1, 5.0#
5196             ExpectBound 1, 1, 5.0#
5197             ExpectBound 2, 1, 20.0#
        Case 32
5199             ExpectVolume 392.7#
5200             ExpectBound 0, -1, -5.0#
5201             ExpectBound 1, -1, -5.0#
5202             ExpectBound 2, -1, 20.0#
5203             ExpectBound 0, 1, 5.0#
5204             ExpectBound 1, 1, 5.0#
5205             ExpectBound 2, 1, 25.0#
        Case 33
5207             ExpectVolume 299.43#
        Case 34
5209             ExpectVolume 318.09#
        Case 35
5211             ExpectVolume 6000.0#
5212             ExpectBound 0, -1, -10.0#
5213             ExpectBound 1, -1, -15.0#
5214             ExpectBound 2, -1, 0.0#
5215             ExpectBound 0, 1, 10.0#
5216             ExpectBound 1, 1, 15.0#
5217             ExpectBound 2, 1, 10.0#
        Case 36
5219             ExpectVolume 6000.0#
5220             ExpectBound 0, -1, -10.0#
5221             ExpectBound 1, -1, -15.0#
5222             ExpectBound 2, -1, 0.0#
5223             ExpectBound 0, 1, 10.0#
5224             ExpectBound 1, 1, 15.0#
5225             ExpectBound 2, 1, 10.0#
        Case 37
5227             ExpectVolume 392.7#
5228             ExpectSize 0, 5.0#
5229             ExpectSize 1, 5.0#
5230             ExpectSize 2, 20.0#
        Case 38
5232             ExpectVolume 12000.0#
5233             ExpectBound 0, -1, 0.0#
5234             ExpectBound 1, -1, 0.0#
5235             ExpectBound 2, -1, 0.0#
5236             ExpectBound 0, 1, 100.0#
5237             ExpectBound 1, 1, 60.0#
5238             ExpectBound 2, 1, 2.0#
5239             ExpectSheet "bend_radius", 1.0#
5240             ExpectSheet "k_factor", 0.44#
5241             ExpectSheet "thickness", 2.0#
        Case 39
5243             ExpectVolume 15000.0#
5244             ExpectBound 0, -1, 0.0#
5245             ExpectBound 1, -1, 0.0#
5246             ExpectBound 2, -1, 0.0#
5247             ExpectBound 0, 1, 100.0#
5248             ExpectBound 1, 1, 60.0#
5249             ExpectBound 2, 1, 2.5#
5250             ExpectSheet "bend_radius", 1.0#
5251             ExpectSheet "k_factor", 0.44#
5252             ExpectSheet "thickness", 2.5#
        Case 40
5254             ExpectVolume 15428.32#
5255             ExpectBound 0, -1, 0.0#
5256             ExpectBound 1, -1, 0.0#
5257             ExpectBound 2, -1, 0.0#
5258             ExpectBound 0, 1, 100.0#
5259             ExpectBound 2, 1, 20.0#
5260             ExpectSheet "bend_radius", 1.0#
5261             ExpectSheet "k_factor", 0.44#
5262             ExpectSheet "thickness", 2.0#
        Case 41
5264             ExpectVolume 16428.32#
5265             ExpectBound 0, -1, 0.0#
5266             ExpectBound 1, -1, 0.0#
5267             ExpectBound 2, -1, 0.0#
5268             ExpectBound 0, 1, 100.0#
5269             ExpectBound 2, 1, 25.0#
5270             ExpectSheet "bend_radius", 1.0#
5271             ExpectSheet "k_factor", 0.44#
5272             ExpectSheet "thickness", 2.0#
        Case 42
5274             ExpectSheet "bend_radius", 1.0#
5275             ExpectSheet "k_factor", 0.44#
5276             ExpectSheet "thickness", 2.0#
        Case 43
5278             ExpectSheet "bend_radius", 1.0#
5279             ExpectSheet "k_factor", 0.44#
5280             ExpectSheet "thickness", 2.0#
        Case 44
5282             ExpectSheet "bend_radius", 1.0#
5283             ExpectSheet "k_factor", 0.44#
5284             ExpectSheet "thickness", 2.0#
        Case 45
5286             ExpectBound 0, -1, 0.0#
5287             ExpectBound 1, -1, 0.0#
5288             ExpectBound 2, -1, 0.0#
5289             ExpectBound 0, 1, 100.0#
5290             ExpectBound 2, 1, 20.0#
5291             ExpectSheet "bend_radius", 1.0#
5292             ExpectSheet "k_factor", 0.44#
5293             ExpectSheet "thickness", 2.0#
        Case 46
5295             ExpectBound 0, -1, 0.0#
5296             ExpectBound 1, -1, 0.0#
5297             ExpectBound 2, -1, 0.0#
5298             ExpectBound 0, 1, 100.0#
5299             ExpectBound 2, 1, 20.0#
5300             ExpectSheet "bend_radius", 1.0#
5301             ExpectSheet "k_factor", 0.44#
5302             ExpectSheet "thickness", 2.0#
        Case 47
5304             ExpectVolume 15428.32#
5305             ExpectBound 0, -1, 0.0#
5306             ExpectBound 1, -1, 0.0#
5307             ExpectBound 2, -1, 0.0#
5308             ExpectBound 0, 1, 100.0#
5309             ExpectBound 2, 1, 20.0#
5310             ExpectSheet "bend_radius", 1.0#
5311             ExpectSheet "k_factor", 0.44#
5312             ExpectSheet "thickness", 2.0#
        Case 49
5314             ExpectBound 0, -1, 0.0#
5315             ExpectBound 1, -1, 0.0#
5316             ExpectBound 2, -1, 0.0#
5317             ExpectBound 2, 1, 20.0#
5318             ExpectSheet "bend_radius", 1.0#
5319             ExpectSheet "k_factor", 0.44#
5320             ExpectSheet "thickness", 2.0#
        Case 50
5322             ExpectBound 0, -1, 0.0#
5323             ExpectBound 1, -1, 0.0#
5324             ExpectBound 2, -1, 0.0#
5325             ExpectBound 2, 1, 20.0#
5326             ExpectSheet "bend_radius", 1.0#
5327             ExpectSheet "k_factor", 0.44#
5328             ExpectSheet "thickness", 2.0#
        Case 51
5330             ExpectBound 0, -1, 0.0#
5331             ExpectBound 1, -1, 0.0#
5332             ExpectBound 2, -1, 0.0#
5333             ExpectBound 2, 1, 20.0#
5334             ExpectSheet "bend_radius", 1.0#
5335             ExpectSheet "k_factor", 0.44#
5336             ExpectSheet "thickness", 2.0#
        Case 52
5338             ExpectBound 0, -1, 0.0#
5339             ExpectBound 1, -1, 0.0#
5340             ExpectBound 2, -1, 0.0#
5341             ExpectBound 2, 1, 20.0#
5342             ExpectSheet "bend_radius", 1.0#
5343             ExpectSheet "k_factor", 0.44#
5344             ExpectSheet "thickness", 2.0#
        Case 53
5346             ExpectBound 0, -1, 0.0#
5347             ExpectBound 1, -1, 0.0#
5348             ExpectBound 2, -1, 0.0#
5349             ExpectBound 2, 1, 20.0#
5350             ExpectSheet "bend_radius", 1.0#
5351             ExpectSheet "k_factor", 0.44#
5352             ExpectSheet "thickness", 2.0#
        Case 54
5354             ExpectBound 0, -1, 0.0#
5355             ExpectBound 1, -1, 0.0#
5356             ExpectBound 2, -1, 0.0#
5357             ExpectBound 2, 1, 20.0#
5358             ExpectSheet "bend_radius", 1.0#
5359             ExpectSheet "k_factor", 0.44#
5360             ExpectSheet "thickness", 2.0#
        Case 55
5362             ExpectVolume 16970.8#
5363             ExpectSheet "bend_radius", 1.0#
5364             ExpectSheet "k_factor", 0.44#
5365             ExpectSheet "thickness", 2.0#
        Case 56
5367             ExpectVolume 17027.88#
5368             ExpectSheet "bend_radius", 1.0#
5369             ExpectSheet "k_factor", 0.44#
5370             ExpectSheet "thickness", 2.0#
        Case 60
5372             ExpectVolume 16970.8#
5373             ExpectSheet "bend_radius", 1.0#
5374             ExpectSheet "k_factor", 0.44#
5375             ExpectSheet "thickness", 2.0#
        Case 61
5377             ExpectSheet "bend_radius", 1.0#
5378             ExpectSheet "k_factor", 0.44#
5379             ExpectSheet "thickness", 2.0#
        Case 62
5381             ExpectBound 0, -1, 0.0#
5382             ExpectBound 1, -1, 0.0#
5383             ExpectBound 2, -1, 0.0#
5384             ExpectBound 2, 1, 20.0#
5385             ExpectSheet "bend_radius", 1.0#
5386             ExpectSheet "k_factor", 0.44#
5387             ExpectSheet "thickness", 2.0#
        Case 63
5389             ExpectVolume 15428.32#
5390             ExpectSheet "bend_radius", 1.0#
5391             ExpectSheet "k_factor", 0.44#
5392             ExpectSheet "thickness", 2.0#
        Case 64
5394             ExpectVolume 15428.32#
5395             ExpectSheet "bend_radius", 1.0#
5396             ExpectSheet "k_factor", 0.44#
5397             ExpectSheet "thickness", 2.0#
        Case 65
5399             ExpectVolume 15428.32#
5400             ExpectSheet "bend_radius", 1.0#
5401             ExpectSheet "k_factor", 0.44#
5402             ExpectSheet "thickness", 2.0#
        Case 66
5404             ExpectVolume 15428.32#
5405             ExpectSheet "bend_radius", 1.0#
5406             ExpectSheet "k_factor", 0.44#
5407             ExpectSheet "thickness", 2.0#
        Case 67
5409             ExpectVolume 11996.14#
5410             ExpectBound 0, -1, 0.0#
5411             ExpectBound 1, -1, 0.0#
5412             ExpectBound 2, -1, 0.0#
5413             ExpectBound 0, 1, 100.0#
5414             ExpectBound 1, 1, 60.0#
5415             ExpectBound 2, 1, 2.0#
5416             ExpectSheet "bend_radius", 1.0#
5417             ExpectSheet "k_factor", 0.44#
5418             ExpectSheet "thickness", 2.0#
        Case 68
5420             ExpectVolume 11989.27#
5421             ExpectBound 0, -1, 0.0#
5422             ExpectBound 1, -1, 0.0#
5423             ExpectBound 2, -1, 0.0#
5424             ExpectBound 0, 1, 100.0#
5425             ExpectBound 1, 1, 60.0#
5426             ExpectBound 2, 1, 2.0#
5427             ExpectSheet "bend_radius", 1.0#
5428             ExpectSheet "k_factor", 0.44#
5429             ExpectSheet "thickness", 2.0#
        Case 69
5431             ExpectVolume 11984.55#
5432             ExpectBound 0, -1, 0.0#
5433             ExpectBound 1, -1, 0.0#
5434             ExpectBound 2, -1, 0.0#
5435             ExpectBound 0, 1, 100.0#
5436             ExpectBound 1, 1, 60.0#
5437             ExpectBound 2, 1, 2.0#
5438             ExpectSheet "bend_radius", 1.0#
5439             ExpectSheet "k_factor", 0.44#
5440             ExpectSheet "thickness", 2.0#
        Case 70
5442             ExpectVolume 11943.45#
5443             ExpectBound 0, -1, 0.0#
5444             ExpectBound 1, -1, 0.0#
5445             ExpectBound 2, -1, 0.0#
5446             ExpectBound 0, 1, 100.0#
5447             ExpectBound 1, 1, 60.0#
5448             ExpectBound 2, 1, 2.0#
5449             ExpectSheet "bend_radius", 1.0#
5450             ExpectSheet "k_factor", 0.44#
5451             ExpectSheet "thickness", 2.0#
        Case 71
5453             ExpectVolume 11830.35#
5454             ExpectBound 0, -1, 0.0#
5455             ExpectBound 1, -1, 0.0#
5456             ExpectBound 2, -1, 0.0#
5457             ExpectBound 0, 1, 100.0#
5458             ExpectBound 1, 1, 60.0#
5459             ExpectBound 2, 1, 2.0#
5460             ExpectSheet "bend_radius", 1.0#
5461             ExpectSheet "k_factor", 0.44#
5462             ExpectSheet "thickness", 2.0#
        Case 72
5464             ExpectVolume 11660.71#
5465             ExpectBound 0, -1, 0.0#
5466             ExpectBound 1, -1, 0.0#
5467             ExpectBound 2, -1, 0.0#
5468             ExpectBound 0, 1, 100.0#
5469             ExpectBound 1, 1, 60.0#
5470             ExpectBound 2, 1, 2.0#
5471             ExpectSheet "bend_radius", 1.0#
5472             ExpectSheet "k_factor", 0.44#
5473             ExpectSheet "thickness", 2.0#
        Case 73
5475             ExpectVolume 11660.71#
5476             ExpectBound 0, -1, 0.0#
5477             ExpectBound 1, -1, 0.0#
5478             ExpectBound 2, -1, 0.0#
5479             ExpectBound 0, 1, 100.0#
5480             ExpectBound 1, 1, 60.0#
5481             ExpectBound 2, 1, 2.0#
5482             ExpectSheet "bend_radius", 1.0#
5483             ExpectSheet "k_factor", 0.44#
5484             ExpectSheet "thickness", 2.0#
        Case 97
5486             ExpectVolume 792.06#
5487             ExpectBound 0, -1, -11.0#
5488             ExpectBound 1, -1, -0.997#
5489             ExpectBound 2, -1, -11.0#
5490             ExpectBound 0, 1, 11.0#
5491             ExpectBound 1, 1, 20.997#
5492             ExpectBound 2, 1, 11.0#
        Case 98
5494             ExpectVolume 792.06#
5495             ExpectBound 0, -1, -11.0#
5496             ExpectBound 1, -1, -20.997#
5497             ExpectBound 2, -1, -11.0#
5498             ExpectBound 0, 1, 11.0#
5499             ExpectBound 1, 1, 0.997#
5500             ExpectBound 2, 1, 11.0#
        Case 99
5502             ExpectVolume 792.06#
5503             ExpectBound 0, -1, -11.0#
5504             ExpectBound 1, -1, -0.997#
5505             ExpectBound 2, -1, -11.0#
5506             ExpectBound 0, 1, 11.0#
5507             ExpectBound 1, 1, 20.997#
5508             ExpectBound 2, 1, 11.0#
        Case 100
5510             ExpectVolume 792.06#
5511             ExpectBound 0, -1, -11.0#
5512             ExpectBound 1, -1, -0.997#
5513             ExpectBound 2, -1, -11.0#
5514             ExpectBound 0, 1, 11.0#
5515             ExpectBound 1, 1, 20.997#
5516             ExpectBound 2, 1, 11.0#
        Case 101
5518             ExpectVolume 792.06#
5519             ExpectBound 0, -1, -11.0#
5520             ExpectBound 1, -1, -0.997#
5521             ExpectBound 2, -1, -11.0#
5522             ExpectBound 0, 1, 11.0#
5523             ExpectBound 1, 1, 20.997#
5524             ExpectBound 2, 1, 11.0#
        Case 102
5526             ExpectVolume 1580.51#
5527             ExpectBound 1, -1, -1.0#
5528             ExpectBound 1, 1, 1.0#
5529             ExpectSize 0, 59.512#
5530             ExpectSize 1, 2.0#
5531             ExpectSize 2, 57.023#
        Case 103
5533             ExpectBound 1, -1, -0.997#
5534             ExpectBound 1, 1, 20.998#
5535             ExpectSize 0, 28.612#
5536             ExpectSize 1, 21.995#
5537             ExpectSize 2, 28.173#
        Case 104
5539             ExpectBound 0, -1, -11.0#
5540             ExpectBound 1, -1, -0.997#
5541             ExpectBound 2, -1, -11.0#
5542             ExpectBound 0, 1, 11.0#
5543             ExpectBound 2, 1, 11.0#
        Case 105
5545             ExpectVolume 9608.63#
5546             ExpectBound 0, -1, 0.0#
5547             ExpectBound 1, -1, 0.0#
5548             ExpectBound 2, -1, 0.0#
5549             ExpectBound 0, 1, 40.0#
5550             ExpectBound 1, 1, 30.0#
5551             ExpectBound 2, 1, 30.0#
    End Select
5553     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5557     Select Case index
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
5584     Select Case index
        Case 9
5586             If number = 1 Then CandidateName = "fillet3-edge-only-var-flag"
5587             If number = 2 Then CandidateName = "fillet3-edge-zero-arrays"
5588             If number = 3 Then CandidateName = "fillet3-control-points-mark256"
5589             If number = 4 Then CandidateName = "createfeature-vertex-radii"
        Case 10
5591             If number = 1 Then CandidateName = "fillet3-edge-only-var-flag"
5592             If number = 2 Then CandidateName = "fillet3-edge-zero-arrays"
5593             If number = 3 Then CandidateName = "fillet3-control-points-mark256"
5594             If number = 4 Then CandidateName = "createfeature-vertex-radii"
        Case 49
5596             If number = 1 Then CandidateName = "length-less-thickness"
5597             If number = 2 Then CandidateName = "profile-less-thickness"
5598             If number = 3 Then CandidateName = "offset-less-thickness"
5599             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5601             If number = 1 Then CandidateName = "length-less-thickness"
5602             If number = 2 Then CandidateName = "profile-less-thickness"
5603             If number = 3 Then CandidateName = "offset-less-thickness"
5604             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5606             If number = 1 Then CandidateName = "length-less-thickness"
5607             If number = 2 Then CandidateName = "profile-less-thickness"
5608             If number = 3 Then CandidateName = "offset-less-thickness"
5609             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5611             If number = 1 Then CandidateName = "length-less-thickness"
5612             If number = 2 Then CandidateName = "profile-less-thickness"
5613             If number = 3 Then CandidateName = "offset-less-thickness"
5614             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5616             If number = 1 Then CandidateName = "length-less-thickness"
5617             If number = 2 Then CandidateName = "profile-less-thickness"
5618             If number = 3 Then CandidateName = "offset-less-thickness"
5619             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5621             If number = 1 Then CandidateName = "length-less-thickness"
5622             If number = 2 Then CandidateName = "profile-less-thickness"
5623             If number = 3 Then CandidateName = "offset-less-thickness"
5624             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5626             If number = 1 Then CandidateName = "reverse-false"
5627             If number = 2 Then CandidateName = "reverse-true"
5628             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5629             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5631             If number = 1 Then CandidateName = "reverse-false"
5632             If number = 2 Then CandidateName = "reverse-true"
5633             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5634             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5636             If number = 1 Then CandidateName = "reverse-false"
5637             If number = 2 Then CandidateName = "reverse-true"
5638             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5639             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5641             If number = 1 Then CandidateName = "reverse-false"
5642             If number = 2 Then CandidateName = "reverse-true"
5643             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5644             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5646             If number = 1 Then CandidateName = "length-less-thickness"
5647             If number = 2 Then CandidateName = "profile-less-thickness"
5648             If number = 3 Then CandidateName = "offset-less-thickness"
5649             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5651             If number = 1 Then CandidateName = "edge-distance-align1"
5652             If number = 2 Then CandidateName = "edge-distance-align2"
5653             If number = 3 Then CandidateName = "face-distance-align1"
5654             If number = 4 Then CandidateName = "face-distance-align2"
5655             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5657             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5658             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5659             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5660             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5661             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5662             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5663             If number = 7 Then CandidateName = "edge-start-vertex"
5664             If number = 8 Then CandidateName = "curve-start-vertex"
5665             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 98
5667             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5668             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5669             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5670             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5671             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5672             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5673             If number = 7 Then CandidateName = "edge-start-vertex"
5674             If number = 8 Then CandidateName = "curve-start-vertex"
5675             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5677             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5678             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5679             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5680             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5681             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5682             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5683             If number = 7 Then CandidateName = "edge-start-vertex"
5684             If number = 8 Then CandidateName = "curve-start-vertex"
5685             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5687             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5688             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5689             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5690             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5691             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5692             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5693             If number = 7 Then CandidateName = "edge-start-vertex"
5694             If number = 8 Then CandidateName = "curve-start-vertex"
5695             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5697             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5698             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5699             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5700             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5701             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5702             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5703             If number = 7 Then CandidateName = "edge-start-vertex"
5704             If number = 8 Then CandidateName = "curve-start-vertex"
5705             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5707             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5708             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5709             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5710             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5711             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5712             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5713             If number = 7 Then CandidateName = "edge-start-vertex"
5714             If number = 8 Then CandidateName = "curve-start-vertex"
5715             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5717             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5718             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5719             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5720             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5721             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5722             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5723             If number = 7 Then CandidateName = "edge-start-vertex"
5724             If number = 8 Then CandidateName = "curve-start-vertex"
5725             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5727             If number = 1 Then CandidateName = "segments-only-height-pitch"
5728             If number = 2 Then CandidateName = "first-pitch-before-insert"
5729             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5734     Select Case index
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
5846     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5850     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5856     Select Case index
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
5932             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5933             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5935             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5936             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5938             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5939             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5941             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5942             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5944             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5945             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5947             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5948             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5950             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5951             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5953             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5954             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5956             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5957             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5959             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5960             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5962             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5963             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5965             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5966             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5968             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5969             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5971             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5972             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5974             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5975             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5977             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5978             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5980             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5981             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5983             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5984             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5986             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5987             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5989             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5990             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5992             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5993             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5995             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5996             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5998             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5999             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
6010             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6015     Select Case index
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
6048     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6051     doc.ClearSelection2 True
6052     StartSketch "XY", Nothing, 0.0#
6053     p = LocalPoint(0.0#, 0.0#, 0.0#)
6054     q = p
6055     p(0) = p(0) - 0.01#
6056     p(1) = p(1) - 0.015#
6057     q(0) = q(0) + 0.01#
6058     q(1) = q(1) + 0.015#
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
6073     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6076     doc.ClearSelection2 True
6077     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6079     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6081     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6082     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6090     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6093     doc.ClearSelection2 True
6094     StartSketch "XY", Nothing, 0.0#
6095     p = LocalPoint(0.0#, 0.0#, 0.0#)
6096     q = p
6097     p(0) = p(0) - 0.01#
6098     p(1) = p(1) - 0.015#
6099     q(0) = q(0) + 0.01#
6100     q(1) = q(1) + 0.015#
6101     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6102     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6104     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6105     EndEntity
6106     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6107     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6108     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6110     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6112     doc.SketchManager.InsertSketch True
6113     Set feature = NewestFeature()
6114     Remember "0", feature
6115     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6118     doc.ClearSelection2 True
6119     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6121     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6123     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6124     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6133     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6136     doc.ClearSelection2 True
6137     StartSketch "XZ", Nothing, 0.0#
6138     p = LocalPoint(0.02#, 0.0#, 0.0#)
6139     q = LocalPoint(0.03#, 0.0#, 0.04#)
6140     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6141     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6143     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6144     EndEntity
6145     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6146     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6147     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6149     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6151     doc.SketchManager.InsertSketch True
6152     Set feature = NewestFeature()
6153     Remember "0", feature
6154     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6157     doc.ClearSelection2 True
6158     Set feature = Ref("last")
6159     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6161     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6163     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6165     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6167     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6168     Remember "1", feature
End Sub

Private Sub Build3()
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
6198     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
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
6211     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6212     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6221     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6224     doc.ClearSelection2 True
6225     StartSketch "XY", Nothing, 0.0#
6226     p = LocalPoint(0.0#, 0.0#, 0.0#)
6227     q = p
6228     p(0) = p(0) - 0.01#
6229     p(1) = p(1) - 0.015#
6230     q(0) = q(0) + 0.01#
6231     q(1) = q(1) + 0.015#
6232     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6233     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6235     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6236     EndEntity
6237     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6238     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6239     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6241     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6243     doc.SketchManager.InsertSketch True
6244     Set feature = NewestFeature()
6245     Remember "0", feature
6246     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6249     doc.ClearSelection2 True
6250     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6252     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6254     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6255     Remember "1", feature
6256     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6259     doc.ClearSelection2 True
6260     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6261     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6263     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6264     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6273     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6276     doc.ClearSelection2 True
6277     StartSketch "XY", Nothing, 0.0#
6278     p = LocalPoint(0.0#, 0.0#, 0.0#)
6279     q = p
6280     p(0) = p(0) - 0.01#
6281     p(1) = p(1) - 0.015#
6282     q(0) = q(0) + 0.01#
6283     q(1) = q(1) + 0.015#
6284     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6285     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6287     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6288     EndEntity
6289     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6290     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6291     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6293     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6295     doc.SketchManager.InsertSketch True
6296     Set feature = NewestFeature()
6297     Remember "0", feature
6298     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6301     doc.ClearSelection2 True
6302     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6304     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6306     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6307     Remember "1", feature
6308     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6311     doc.ClearSelection2 True
6312     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6313     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6315     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6316     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6324     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6327     doc.ClearSelection2 True
6328     StartSketch "XY", Nothing, 0.0#
6329     p = LocalPoint(0.0#, 0.0#, 0.0#)
6330     q = p
6331     p(0) = p(0) - 0.01#
6332     p(1) = p(1) - 0.015#
6333     q(0) = q(0) + 0.01#
6334     q(1) = q(1) + 0.015#
6335     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6336     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6338     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6339     EndEntity
6340     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6341     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6342     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6344     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6346     doc.SketchManager.InsertSketch True
6347     Set feature = NewestFeature()
6348     Remember "0", feature
6349     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6352     doc.ClearSelection2 True
6353     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6355     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6357     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6358     Remember "1", feature
6359     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6362     doc.ClearSelection2 True
6363     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6365     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6366     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6367     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6375     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6378     doc.ClearSelection2 True
6379     StartSketch "XY", Nothing, 0.0#
6380     p = LocalPoint(0.0#, 0.0#, 0.0#)
6381     q = p
6382     p(0) = p(0) - 0.01#
6383     p(1) = p(1) - 0.015#
6384     q(0) = q(0) + 0.01#
6385     q(1) = q(1) + 0.015#
6386     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6387     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6389     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6390     EndEntity
6391     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6392     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6393     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6395     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6397     doc.SketchManager.InsertSketch True
6398     Set feature = NewestFeature()
6399     Remember "0", feature
6400     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6403     doc.ClearSelection2 True
6404     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6406     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6408     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6409     Remember "1", feature
6410     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6413     doc.ClearSelection2 True
6414     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6416     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6417     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6418     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6426     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6429     doc.ClearSelection2 True
6430     StartSketch "XY", Nothing, 0.0#
6431     p = LocalPoint(0.0#, 0.0#, 0.0#)
6432     q = p
6433     p(0) = p(0) - 0.01#
6434     p(1) = p(1) - 0.015#
6435     q(0) = q(0) + 0.01#
6436     q(1) = q(1) + 0.015#
6437     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6438     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6440     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6441     EndEntity
6442     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6443     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6444     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6446     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6448     doc.SketchManager.InsertSketch True
6449     Set feature = NewestFeature()
6450     Remember "0", feature
6451     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6454     doc.ClearSelection2 True
6455     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6457     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6459     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6460     Remember "1", feature
6461     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6464     doc.ClearSelection2 True
6465     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6466     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6468     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6469     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6470     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6480     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6483     doc.ClearSelection2 True
6484     StartSketch "XY", Nothing, 0.0#
6485     p = LocalPoint(0.0#, 0.0#, 0.0#)
6486     q = p
6487     p(0) = p(0) - 0.01#
6488     p(1) = p(1) - 0.015#
6489     q(0) = q(0) + 0.01#
6490     q(1) = q(1) + 0.015#
6491     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6492     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6494     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6495     EndEntity
6496     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6497     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6498     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6500     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6502     doc.SketchManager.InsertSketch True
6503     Set feature = NewestFeature()
6504     Remember "0", feature
6505     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6508     doc.ClearSelection2 True
6509     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6511     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6513     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6514     Remember "1", feature
6515     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6518     doc.ClearSelection2 True
6519     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6520     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6521     If Not IsFilletCandidate(probeCandidate) Then
6522         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6523         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6525         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6526         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6527         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6529         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6531     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6532     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6542     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6545     doc.ClearSelection2 True
6546     StartSketch "XY", Nothing, 0.0#
6547     p = LocalPoint(0.0#, 0.0#, 0.0#)
6548     q = p
6549     p(0) = p(0) - 0.01#
6550     p(1) = p(1) - 0.015#
6551     q(0) = q(0) + 0.01#
6552     q(1) = q(1) + 0.015#
6553     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6554     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6556     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6557     EndEntity
6558     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6559     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6560     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6562     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6564     doc.SketchManager.InsertSketch True
6565     Set feature = NewestFeature()
6566     Remember "0", feature
6567     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6570     doc.ClearSelection2 True
6571     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6573     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6575     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6576     Remember "1", feature
6577     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6580     doc.ClearSelection2 True
6581     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6582     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6583     If Not IsFilletCandidate(probeCandidate) Then
6584         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6585         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6587         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6588         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6589         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6591         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6593     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6594     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6602     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6605     doc.ClearSelection2 True
6606     StartSketch "XY", Nothing, 0.0#
6607     p = LocalPoint(0.0#, 0.0#, 0.0#)
6608     q = p
6609     p(0) = p(0) - 0.01#
6610     p(1) = p(1) - 0.015#
6611     q(0) = q(0) + 0.01#
6612     q(1) = q(1) + 0.015#
6613     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6614     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6616     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6617     EndEntity
6618     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6619     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6620     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6624     doc.SketchManager.InsertSketch True
6625     Set feature = NewestFeature()
6626     Remember "0", feature
6627     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6630     doc.ClearSelection2 True
6631     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6633     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6635     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6636     Remember "1", feature
6637     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6640     doc.ClearSelection2 True
6641     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6643     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6644     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6645     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6653     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6656     doc.ClearSelection2 True
6657     StartSketch "XY", Nothing, 0.0#
6658     p = LocalPoint(0.0#, 0.0#, 0.0#)
6659     q = p
6660     p(0) = p(0) - 0.01#
6661     p(1) = p(1) - 0.015#
6662     q(0) = q(0) + 0.01#
6663     q(1) = q(1) + 0.015#
6664     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6665     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6667     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6668     EndEntity
6669     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6670     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6671     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6673     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6675     doc.SketchManager.InsertSketch True
6676     Set feature = NewestFeature()
6677     Remember "0", feature
6678     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6681     doc.ClearSelection2 True
6682     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6684     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6686     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6687     Remember "1", feature
6688     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6691     doc.ClearSelection2 True
6692     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6694     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6695     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6696     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6704     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6707     doc.ClearSelection2 True
6708     StartSketch "XY", Nothing, 0.0#
6709     p = LocalPoint(0.0#, 0.0#, 0.0#)
6710     q = p
6711     p(0) = p(0) - 0.01#
6712     p(1) = p(1) - 0.015#
6713     q(0) = q(0) + 0.01#
6714     q(1) = q(1) + 0.015#
6715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6716     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6718     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6719     EndEntity
6720     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6721     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6722     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6724     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6726     doc.SketchManager.InsertSketch True
6727     Set feature = NewestFeature()
6728     Remember "0", feature
6729     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6732     doc.ClearSelection2 True
6733     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6735     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6737     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6738     Remember "1", feature
6739     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6740     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6742     doc.ClearSelection2 True
6743     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6744     If swMajor >= 34 Then
6745         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6747         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6750         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6752     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6753     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6761     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6764     doc.ClearSelection2 True
6765     StartSketch "XY", Nothing, 0.0#
6766     p = LocalPoint(0.0#, 0.0#, 0.0#)
6767     q = p
6768     p(0) = p(0) - 0.01#
6769     p(1) = p(1) - 0.015#
6770     q(0) = q(0) + 0.01#
6771     q(1) = q(1) + 0.015#
6772     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6773     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6775     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6776     EndEntity
6777     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6778     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6779     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6781     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6783     doc.SketchManager.InsertSketch True
6784     Set feature = NewestFeature()
6785     Remember "0", feature
6786     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6789     doc.ClearSelection2 True
6790     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6792     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6794     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6795     Remember "1", feature
6796     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6799     doc.ClearSelection2 True
6800     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6801     If swMajor >= 34 Then
6802         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6804         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6807         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6809     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6810     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6818     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6821     doc.ClearSelection2 True
6822     StartSketch "XY", Nothing, 0.0#
6823     p = LocalPoint(0.0#, 0.0#, 0.0#)
6824     q = p
6825     p(0) = p(0) - 0.01#
6826     p(1) = p(1) - 0.015#
6827     q(0) = q(0) + 0.01#
6828     q(1) = q(1) + 0.015#
6829     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6830     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6832     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6833     EndEntity
6834     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6835     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6836     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6838     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6840     doc.SketchManager.InsertSketch True
6841     Set feature = NewestFeature()
6842     Remember "0", feature
6843     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6846     doc.ClearSelection2 True
6847     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6849     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6851     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6852     Remember "1", feature
6853     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6856     doc.ClearSelection2 True
6857     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6858     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6859     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6867     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6870     doc.ClearSelection2 True
6871     StartSketch "XY", Nothing, 0.0#
6872     p = LocalPoint(0.0#, 0.0#, 0.0#)
6873     q = p
6874     p(0) = p(0) - 0.01#
6875     p(1) = p(1) - 0.015#
6876     q(0) = q(0) + 0.01#
6877     q(1) = q(1) + 0.015#
6878     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6879     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6881     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6882     EndEntity
6883     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6884     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6885     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6887     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6889     doc.SketchManager.InsertSketch True
6890     Set feature = NewestFeature()
6891     Remember "0", feature
6892     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6895     doc.ClearSelection2 True
6896     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6898     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6900     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6901     Remember "1", feature
6902     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6905     doc.ClearSelection2 True
6906     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6907     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6908     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6916     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6919     doc.ClearSelection2 True
6920     StartSketch "XY", Nothing, 0.0#
6921     p = LocalPoint(0.0#, 0.0#, 0.0#)
6922     q = p
6923     p(0) = p(0) - 0.01#
6924     p(1) = p(1) - 0.015#
6925     q(0) = q(0) + 0.01#
6926     q(1) = q(1) + 0.015#
6927     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6928     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6930     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6931     EndEntity
6932     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6933     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6934     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6936     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6938     doc.SketchManager.InsertSketch True
6939     Set feature = NewestFeature()
6940     Remember "0", feature
6941     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6944     doc.ClearSelection2 True
6945     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6947     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6949     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6950     Remember "1", feature
6951     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6954     doc.ClearSelection2 True
6955     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6957     doc.InsertFeatureShell 0.0015#, False
6958     Set feature = NewestFeature()
6959     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6961     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6962     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6970     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6973     doc.ClearSelection2 True
6974     StartSketch "XY", Nothing, 0.0#
6975     p = LocalPoint(0.0#, 0.0#, 0.0#)
6976     q = p
6977     p(0) = p(0) - 0.01#
6978     p(1) = p(1) - 0.015#
6979     q(0) = q(0) + 0.01#
6980     q(1) = q(1) + 0.015#
6981     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6982     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6984     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6985     EndEntity
6986     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6987     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6988     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6990     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6992     doc.SketchManager.InsertSketch True
6993     Set feature = NewestFeature()
6994     Remember "0", feature
6995     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6998     doc.ClearSelection2 True
6999     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7001     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7003     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7004     Remember "1", feature
7005     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7008     doc.ClearSelection2 True
7009     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7011     doc.InsertFeatureShell 0.002#, False
7012     Set feature = NewestFeature()
7013     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7015     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7016     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7027     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7030     doc.ClearSelection2 True
7031     StartSketch "XY", Nothing, 0.0#
7032     p = LocalPoint(0.0#, 0.0#, 0.0#)
7033     q = LocalPoint(0.06#, 0.04#, 0.0#)
7034     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7035     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7037     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7038     EndEntity
7039     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7040     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7041     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7043     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7045     doc.SketchManager.InsertSketch True
7046     Set feature = NewestFeature()
7047     Remember "0", feature
7048     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7051     doc.ClearSelection2 True
7052     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7054     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7056     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7057     Remember "1", feature
7058     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7061     doc.ClearSelection2 True
7062     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7063     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7065     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7066     Remember "hole", feature
7067     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7070     doc.ClearSelection2 True
7071     Set axis1 = WorldAxis(1, 0, 0)
7072     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7074     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7076     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7078     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7079     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7081     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7083     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7084     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7095     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7098     doc.ClearSelection2 True
7099     StartSketch "XY", Nothing, 0.0#
7100     p = LocalPoint(0.0#, 0.0#, 0.0#)
7101     q = LocalPoint(0.06#, 0.04#, 0.0#)
7102     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7103     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7105     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7106     EndEntity
7107     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7108     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7109     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7111     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7113     doc.SketchManager.InsertSketch True
7114     Set feature = NewestFeature()
7115     Remember "0", feature
7116     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7119     doc.ClearSelection2 True
7120     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7122     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7124     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7125     Remember "1", feature
7126     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7129     doc.ClearSelection2 True
7130     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7131     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7133     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7134     Remember "hole", feature
7135     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7138     doc.ClearSelection2 True
7139     Set axis1 = WorldAxis(1, 0, 0)
7140     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7142     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7144     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7146     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7147     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7149     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7151     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7152     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7161     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7164     doc.ClearSelection2 True
7165     StartSketch "XY", Nothing, 0.0#
7166     p = LocalPoint(0.0#, 0.0#, 0.0#)
7167     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7168     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7170     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7171     EndEntity
7172     Require segment, "Sketch entity creation failed"
7173     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7175     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7177     doc.SketchManager.InsertSketch True
7178     Set feature = NewestFeature()
7179     Remember "0", feature
7180     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7183     doc.ClearSelection2 True
7184     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7186     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7188     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7189     Remember "1", feature
7190     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7193     doc.ClearSelection2 True
7194     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7195     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7197     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7198     Remember "hole", feature
7199     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7202     doc.ClearSelection2 True
7203     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7207     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7208     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7210     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7212     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7213     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7222     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7225     doc.ClearSelection2 True
7226     StartSketch "XY", Nothing, 0.0#
7227     p = LocalPoint(0.0#, 0.0#, 0.0#)
7228     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7229     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7231     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7232     EndEntity
7233     Require segment, "Sketch entity creation failed"
7234     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7236     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7238     doc.SketchManager.InsertSketch True
7239     Set feature = NewestFeature()
7240     Remember "0", feature
7241     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7244     doc.ClearSelection2 True
7245     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7247     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7249     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7250     Remember "1", feature
7251     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7254     doc.ClearSelection2 True
7255     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7256     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7258     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7259     Remember "hole", feature
7260     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7263     doc.ClearSelection2 True
7264     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7266     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7268     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7269     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7271     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7273     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7274     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7282     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7285     doc.ClearSelection2 True
7286     StartSketch "XY", Nothing, 0.0#
7287     p = LocalPoint(0.0#, 0.0#, 0.0#)
7288     q = p
7289     p(0) = p(0) - 0.01#
7290     p(1) = p(1) - 0.015#
7291     q(0) = q(0) + 0.01#
7292     q(1) = q(1) + 0.015#
7293     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7294     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7296     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7297     EndEntity
7298     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7299     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7300     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7302     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7304     doc.SketchManager.InsertSketch True
7305     Set feature = NewestFeature()
7306     Remember "0", feature
7307     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7310     doc.ClearSelection2 True
7311     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7313     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7315     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7316     Remember "1", feature
7317     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7320     doc.ClearSelection2 True
7321     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7322     p = LocalPoint(0.0#, 0.015#, 0.005#)
7323     q = p
7324     p(0) = p(0) - 0.0025#
7325     p(1) = p(1) - 0.0025#
7326     q(0) = q(0) + 0.0025#
7327     q(1) = q(1) + 0.0025#
7328     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7329     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7331     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7332     EndEntity
7333     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7334     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7335     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7339     doc.SketchManager.InsertSketch True
7340     Set feature = NewestFeature()
7341     Remember "boss_profile", feature
7342     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7345     doc.ClearSelection2 True
7346     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7348     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7350     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7351     Remember "boss", feature
7352     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7355     doc.ClearSelection2 True
7356     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7358     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7360     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7361     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7363     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7365     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7366     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
7385     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
7409     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7412     doc.ClearSelection2 True
7413     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7414     p = LocalPoint(0.0#, 0.015#, 0.005#)
7415     q = p
7416     p(0) = p(0) - 0.003#
7417     p(1) = p(1) - 0.0025#
7418     q(0) = q(0) + 0.003#
7419     q(1) = q(1) + 0.0025#
7420     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7421     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7423     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7424     EndEntity
7425     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7426     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7427     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7431     doc.SketchManager.InsertSketch True
7432     Set feature = NewestFeature()
7433     Remember "boss_profile", feature
7434     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7437     doc.ClearSelection2 True
7438     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7440     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7442     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7443     Remember "boss", feature
7444     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7447     doc.ClearSelection2 True
7448     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7450     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7452     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7453     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7455     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7457     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7458     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7467     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7470     doc.ClearSelection2 True
7471     StartSketch "XY", Nothing, 0.0#
7472     p = LocalPoint(0.0#, 0.0#, 0.0#)
7473     q = LocalPoint(0.03#, 0.0#, 0.0#)
7474     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7475     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7477     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7478     EndEntity
7479     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7481     segment.ConstructionGeometry = False
7482     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7483     p = LocalPoint(0.03#, 0.0#, 0.0#)
7484     q = LocalPoint(0.04#, 0.01#, 0.0#)
7485     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7486     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7487     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7489     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7490     EndEntity
7491     Require segment, "Sketch entity creation failed"
7492     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7493     p = LocalPoint(0.04#, 0.01#, 0.0#)
7494     q = LocalPoint(0.04#, 0.03#, 0.0#)
7495     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7496     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7498     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7499     EndEntity
7500     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7502     segment.ConstructionGeometry = False
7503     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7505     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7507     doc.SketchManager.InsertSketch True
7508     Set feature = NewestFeature()
7509     Remember "path", feature
7510     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7513     doc.ClearSelection2 True
7514     StartSketch "YZ", Nothing, 0.0#
7515     p = LocalPoint(0.0#, 0.0#, 0.0#)
7516     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7517     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7519     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7520     EndEntity
7521     Require segment, "Sketch entity creation failed"
7522     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7524     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7526     doc.SketchManager.InsertSketch True
7527     Set feature = NewestFeature()
7528     Remember "profile", feature
7529     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7532     doc.ClearSelection2 True
7533     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7535     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7536     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7538     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7540     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7541     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7550     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7553     doc.ClearSelection2 True
7554     StartSketch "XY", Nothing, 0.0#
7555     p = LocalPoint(0.0#, 0.0#, 0.0#)
7556     q = LocalPoint(0.03#, 0.0#, 0.0#)
7557     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7558     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7560     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7561     EndEntity
7562     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7564     segment.ConstructionGeometry = False
7565     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7566     p = LocalPoint(0.03#, 0.0#, 0.0#)
7567     q = LocalPoint(0.04#, 0.01#, 0.0#)
7568     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7569     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7570     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7572     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7573     EndEntity
7574     Require segment, "Sketch entity creation failed"
7575     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7576     p = LocalPoint(0.04#, 0.01#, 0.0#)
7577     q = LocalPoint(0.04#, 0.03#, 0.0#)
7578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7579     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7581     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7582     EndEntity
7583     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7585     segment.ConstructionGeometry = False
7586     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7588     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7590     doc.SketchManager.InsertSketch True
7591     Set feature = NewestFeature()
7592     Remember "path", feature
7593     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7596     doc.ClearSelection2 True
7597     StartSketch "YZ", Nothing, 0.0#
7598     p = LocalPoint(0.0#, 0.0#, 0.0#)
7599     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7600     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7602     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7603     EndEntity
7604     Require segment, "Sketch entity creation failed"
7605     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7609     doc.SketchManager.InsertSketch True
7610     Set feature = NewestFeature()
7611     Remember "profile", feature
7612     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7615     doc.ClearSelection2 True
7616     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7618     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7619     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7621     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7623     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7624     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7633     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7636     doc.ClearSelection2 True
7637     StartSketch "XY", Nothing, 0.0#
7638     p = LocalPoint(0.0#, 0.0#, 0.0#)
7639     q = p
7640     p(0) = p(0) - 0.01#
7641     p(1) = p(1) - 0.01#
7642     q(0) = q(0) + 0.01#
7643     q(1) = q(1) + 0.01#
7644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7645     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7647     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7648     EndEntity
7649     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7650     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7651     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7655     doc.SketchManager.InsertSketch True
7656     Set feature = NewestFeature()
7657     Remember "bottom", feature
7658     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7661     doc.ClearSelection2 True
7662     StartSketch "XY", Nothing, 0.03#
7663     p = LocalPoint(0.0#, 0.0#, 0.03#)
7664     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7665     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7667     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7668     EndEntity
7669     Require segment, "Sketch entity creation failed"
7670     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7672     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7674     doc.SketchManager.InsertSketch True
7675     Set feature = NewestFeature()
7676     Remember "top", feature
7677     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7680     doc.ClearSelection2 True
7681     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7683     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7684     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7686     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7688     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7689     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7698     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7701     doc.ClearSelection2 True
7702     StartSketch "XY", Nothing, 0.0#
7703     p = LocalPoint(0.0#, 0.0#, 0.0#)
7704     q = p
7705     p(0) = p(0) - 0.01#
7706     p(1) = p(1) - 0.01#
7707     q(0) = q(0) + 0.01#
7708     q(1) = q(1) + 0.01#
7709     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7710     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7712     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7713     EndEntity
7714     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7715     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7716     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7720     doc.SketchManager.InsertSketch True
7721     Set feature = NewestFeature()
7722     Remember "bottom", feature
7723     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7726     doc.ClearSelection2 True
7727     StartSketch "XY", Nothing, 0.04#
7728     p = LocalPoint(0.0#, 0.0#, 0.04#)
7729     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7730     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7732     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7733     EndEntity
7734     Require segment, "Sketch entity creation failed"
7735     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7739     doc.SketchManager.InsertSketch True
7740     Set feature = NewestFeature()
7741     Remember "top", feature
7742     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7745     doc.ClearSelection2 True
7746     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7748     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7749     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7751     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7753     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7754     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7763     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
7767     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7769     Set feature = doc.FirstFeature()
7770     Remember "0", feature
7771     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7774     doc.ClearSelection2 True
7775     StartSketch "XY", Nothing, 0.0#
7776     p = LocalPoint(0.0#, 0.0#, 0.0#)
7777     q = p
7778     p(0) = p(0) - 0.01#
7779     p(1) = p(1) - 0.015#
7780     q(0) = q(0) + 0.01#
7781     q(1) = q(1) + 0.015#
7782     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7783     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7785     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7786     EndEntity
7787     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7788     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7789     Set widthDimension = lastDimension
7790     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7792     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7794     doc.SketchManager.InsertSketch True
7795     Set feature = NewestFeature()
7796     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7797     Set widthDimension = Nothing
7798     Remember "1", feature
7799     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7802     doc.ClearSelection2 True
7803     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7805     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7807     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7808     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7810     Set display = feature.GetFirstDisplayDimension()
7811     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7813     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7814     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7823     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7826     doc.ClearSelection2 True
7827     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7829     Set feature = doc.FirstFeature()
7830     Remember "0", feature
7831     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7834     doc.ClearSelection2 True
7835     StartSketch "XY", Nothing, 0.0#
7836     p = LocalPoint(0.0#, 0.0#, 0.0#)
7837     q = p
7838     p(0) = p(0) - 0.0125#
7839     p(1) = p(1) - 0.015#
7840     q(0) = q(0) + 0.0125#
7841     q(1) = q(1) + 0.015#
7842     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7843     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7845     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7846     EndEntity
7847     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7848     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7849     Set widthDimension = lastDimension
7850     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7852     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7854     doc.SketchManager.InsertSketch True
7855     Set feature = NewestFeature()
7856     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7857     Set widthDimension = Nothing
7858     Remember "1", feature
7859     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7862     doc.ClearSelection2 True
7863     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7865     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7867     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7868     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7870     Set display = feature.GetFirstDisplayDimension()
7871     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7873     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7874     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7881     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7884     doc.ClearSelection2 True
7885     StartSketch "XY", Nothing, 0.015#
7886     p = LocalPoint(0.0#, 0.0#, 0.015#)
7887     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7888     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7890     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7891     EndEntity
7892     Require segment, "Sketch entity creation failed"
7893     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7895     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7897     doc.SketchManager.InsertSketch True
7898     Set feature = NewestFeature()
7899     Remember "0", feature
7900     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7903     doc.ClearSelection2 True
7904     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7906     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7908     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7909     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7916     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7919     doc.ClearSelection2 True
7920     StartSketch "XY", Nothing, 0.02#
7921     p = LocalPoint(0.0#, 0.0#, 0.02#)
7922     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7923     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7925     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7926     EndEntity
7927     Require segment, "Sketch entity creation failed"
7928     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7930     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7932     doc.SketchManager.InsertSketch True
7933     Set feature = NewestFeature()
7934     Remember "0", feature
7935     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7938     doc.ClearSelection2 True
7939     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7941     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7943     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7944     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7952     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7955     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7957     doc.SketchManager.Insert3DSketch True
7958     p = Array(0.0#, 0.0#, 0.0#)
7959     q = Array(0.02#, 0.0#, 0.0#)
7960     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7961     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7963     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7964     EndEntity
7965     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7967     segment.ConstructionGeometry = False
7968     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7969     p = Array(0.02#, 0.0#, 0.0#)
7970     q = Array(0.02#, 0.02#, 0.01#)
7971     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7972     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7974     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7975     EndEntity
7976     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7978     segment.ConstructionGeometry = False
7979     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7981     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7983     doc.SketchManager.Insert3DSketch True
7984     Set feature = NewestFeature()
7985     Remember "path", feature
7986     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7989     doc.ClearSelection2 True
7990     StartSketch "YZ", Nothing, 0.0#
7991     p = LocalPoint(0.0#, 0.0#, 0.0#)
7992     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7993     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7995     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7996     EndEntity
7997     Require segment, "Sketch entity creation failed"
7998     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8000     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8002     doc.SketchManager.InsertSketch True
8003     Set feature = NewestFeature()
8004     Remember "profile", feature
8005     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8008     doc.ClearSelection2 True
8009     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8011     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8012     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8014     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8016     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8017     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8025     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8028     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8030     doc.SketchManager.Insert3DSketch True
8031     p = Array(0.0#, 0.0#, 0.0#)
8032     q = Array(0.02#, 0.0#, 0.0#)
8033     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8034     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8036     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8037     EndEntity
8038     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8040     segment.ConstructionGeometry = False
8041     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8042     p = Array(0.02#, 0.0#, 0.0#)
8043     q = Array(0.02#, 0.02#, 0.015#)
8044     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8045     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8047     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8048     EndEntity
8049     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8051     segment.ConstructionGeometry = False
8052     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8054     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8056     doc.SketchManager.Insert3DSketch True
8057     Set feature = NewestFeature()
8058     Remember "path", feature
8059     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8062     doc.ClearSelection2 True
8063     StartSketch "YZ", Nothing, 0.0#
8064     p = LocalPoint(0.0#, 0.0#, 0.0#)
8065     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8066     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8068     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8069     EndEntity
8070     Require segment, "Sketch entity creation failed"
8071     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8073     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8075     doc.SketchManager.InsertSketch True
8076     Set feature = NewestFeature()
8077     Remember "profile", feature
8078     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8081     doc.ClearSelection2 True
8082     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8084     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8085     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8087     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8089     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8090     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8102     doc.ClearSelection2 True
8103     StartSketch "XY", Nothing, 0.0#
8104     p = LocalPoint(0.0#, 0.0#, 0.0#)
8105     q = p
8106     p(0) = p(0) - 0.01#
8107     p(1) = p(1) - 0.015#
8108     q(0) = q(0) + 0.01#
8109     q(1) = q(1) + 0.015#
8110     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8111     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8113     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8114     EndEntity
8115     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8116     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8117     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8119     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8121     doc.SketchManager.InsertSketch True
8122     Set feature = NewestFeature()
8123     Remember "0", feature
8124     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8127     doc.ClearSelection2 True
8128     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8130     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8132     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8133     Remember "1", feature
8134     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8137     doc.ClearSelection2 True
8138     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8140     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8142     doc.GraphicsRedraw2
8143     Set feature = lastFeature
8144     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8153     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8156     doc.ClearSelection2 True
8157     StartSketch "XY", Nothing, 0.0#
8158     p = LocalPoint(0.0#, 0.0#, 0.0#)
8159     q = p
8160     p(0) = p(0) - 0.01#
8161     p(1) = p(1) - 0.015#
8162     q(0) = q(0) + 0.01#
8163     q(1) = q(1) + 0.015#
8164     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8165     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8167     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8168     EndEntity
8169     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8170     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8171     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8173     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8175     doc.SketchManager.InsertSketch True
8176     Set feature = NewestFeature()
8177     Remember "0", feature
8178     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8181     doc.ClearSelection2 True
8182     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8184     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8186     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8187     Remember "1", feature
8188     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8191     doc.ClearSelection2 True
8192     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8194     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8196     doc.GraphicsRedraw2
8197     Set feature = lastFeature
8198     Remember "2", feature
8199     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8202     doc.ClearSelection2 True
8203     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8205     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8207     doc.GraphicsRedraw2
8208     Set feature = lastFeature
8209     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8216     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8219     doc.ClearSelection2 True
8220     StartSketch "XY", Nothing, 0.0#
8221     p = LocalPoint(0.0#, 0.0#, 0.0#)
8222     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
8223     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8225     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8226     EndEntity
8227     Require segment, "Sketch entity creation failed"
8228     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8230     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8232     doc.SketchManager.InsertSketch True
8233     Set feature = NewestFeature()
8234     Remember "0", feature
8235     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8238     doc.ClearSelection2 True
8239     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8241     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8243     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8244     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8252     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8255     doc.ClearSelection2 True
8256     StartSketch "XY", Nothing, 0.0#
8257     p = LocalPoint(0.0#, 0.0#, 0.0#)
8258     q = LocalPoint(0.1#, 0.06#, 0.0#)
8259     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8260     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8262     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8263     EndEntity
8264     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8265     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8266     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8270     doc.SketchManager.InsertSketch True
8271     Set feature = NewestFeature()
8272     Remember "0", feature
8273     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8276     doc.ClearSelection2 True
8277     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8278     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8286     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8289     doc.ClearSelection2 True
8290     StartSketch "XY", Nothing, 0.0#
8291     p = LocalPoint(0.0#, 0.0#, 0.0#)
8292     q = LocalPoint(0.1#, 0.06#, 0.0#)
8293     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8306     Remember "0", feature
8307     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8310     doc.ClearSelection2 True
8311     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8312     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8321     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8324     doc.ClearSelection2 True
8325     StartSketch "XY", Nothing, 0.0#
8326     p = LocalPoint(0.0#, 0.0#, 0.0#)
8327     q = LocalPoint(0.1#, 0.06#, 0.0#)
8328     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8329     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8331     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8332     EndEntity
8333     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8334     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8335     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8339     doc.SketchManager.InsertSketch True
8340     Set feature = NewestFeature()
8341     Remember "0", feature
8342     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8345     doc.ClearSelection2 True
8346     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8347     Remember "1", feature
8348     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8351     doc.ClearSelection2 True
8352     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8353     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8354     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8363     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8366     doc.ClearSelection2 True
8367     StartSketch "XY", Nothing, 0.0#
8368     p = LocalPoint(0.0#, 0.0#, 0.0#)
8369     q = LocalPoint(0.1#, 0.06#, 0.0#)
8370     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8371     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8373     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8374     EndEntity
8375     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8376     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8377     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8379     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8381     doc.SketchManager.InsertSketch True
8382     Set feature = NewestFeature()
8383     Remember "0", feature
8384     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8387     doc.ClearSelection2 True
8388     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8389     Remember "1", feature
8390     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8391     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8393     doc.ClearSelection2 True
8394     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8395     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8396     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8405     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8408     doc.ClearSelection2 True
8409     StartSketch "XY", Nothing, 0.0#
8410     p = LocalPoint(0.0#, 0.0#, 0.0#)
8411     q = LocalPoint(0.1#, 0.06#, 0.0#)
8412     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8413     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8415     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8416     EndEntity
8417     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8418     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8419     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8421     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8423     doc.SketchManager.InsertSketch True
8424     Set feature = NewestFeature()
8425     Remember "0", feature
8426     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8429     doc.ClearSelection2 True
8430     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8431     Remember "1", feature
8432     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8435     doc.ClearSelection2 True
8436     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8437     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8438     Remember "2", feature
End Sub

Private Sub Build43()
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
8474     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8477     doc.ClearSelection2 True
8478     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8479     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8480     Remember "2", feature
End Sub

Private Sub Build44()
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
8516     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8519     doc.ClearSelection2 True
8520     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8521     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8522     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8532     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8535     doc.ClearSelection2 True
8536     StartSketch "XY", Nothing, 0.0#
8537     p = LocalPoint(0.0#, 0.0#, 0.0#)
8538     q = LocalPoint(0.1#, 0.06#, 0.0#)
8539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8540     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8542     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8543     EndEntity
8544     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8545     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8546     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8548     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8550     doc.SketchManager.InsertSketch True
8551     Set feature = NewestFeature()
8552     Remember "0", feature
8553     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8556     doc.ClearSelection2 True
8557     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8558     Remember "1", feature
8559     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8562     doc.ClearSelection2 True
8563     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8564     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8565     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8566     Remember "2", feature
End Sub

Private Sub Build46()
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
8603     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8606     doc.ClearSelection2 True
8607     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8608     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8609     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8610     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8619     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8622     doc.ClearSelection2 True
8623     StartSketch "XY", Nothing, 0.0#
8624     p = LocalPoint(0.0#, 0.0#, 0.0#)
8625     q = LocalPoint(0.1#, 0.06#, 0.0#)
8626     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8627     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8629     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8630     EndEntity
8631     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8632     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8633     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8635     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8637     doc.SketchManager.InsertSketch True
8638     Set feature = NewestFeature()
8639     Remember "0", feature
8640     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8641     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8643     doc.ClearSelection2 True
8644     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8645     Remember "1", feature
8646     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8649     doc.ClearSelection2 True
8650     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8651     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8652     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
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
8692     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8695     doc.ClearSelection2 True
8696     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8697     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8698     Set flangeEdges(0) = segment
8699     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8700     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8701     Set flangeEdges(1) = segment
8702     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8703     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8704     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8705     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8714     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8717     doc.ClearSelection2 True
8718     StartSketch "XY", Nothing, 0.0#
8719     p = LocalPoint(0.0#, 0.0#, 0.0#)
8720     q = LocalPoint(0.1#, 0.06#, 0.0#)
8721     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8722     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8724     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8725     EndEntity
8726     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8727     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8728     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8730     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8732     doc.SketchManager.InsertSketch True
8733     Set feature = NewestFeature()
8734     Remember "0", feature
8735     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8738     doc.ClearSelection2 True
8739     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8740     Remember "1", feature
8741     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8744     doc.ClearSelection2 True
8745     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8746     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8747     Set flangeEdges(0) = segment
8748     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8749     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8750     Set flangeEdges(1) = segment
8751     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8752     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8753     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8754     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8766     doc.ClearSelection2 True
8767     StartSketch "XY", Nothing, 0.0#
8768     p = LocalPoint(0.0#, 0.0#, 0.0#)
8769     q = LocalPoint(0.1#, 0.06#, 0.0#)
8770     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8771     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8773     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8774     EndEntity
8775     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8776     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8777     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8779     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8781     doc.SketchManager.InsertSketch True
8782     Set feature = NewestFeature()
8783     Remember "0", feature
8784     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8787     doc.ClearSelection2 True
8788     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8789     Remember "1", feature
8790     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8793     doc.ClearSelection2 True
8794     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8795     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8796     Set flangeEdges(0) = segment
8797     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8798     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8799     Set flangeEdges(1) = segment
8800     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8801     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8802     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8803     Remember "2", feature
End Sub

Private Sub Build52()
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
8819     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8839     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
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
8850     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8851     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8852     Remember "2", feature
End Sub

Private Sub Build53()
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
8868     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8888     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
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
8899     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8900     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8901     Remember "2", feature
End Sub

Private Sub Build54()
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
8917     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8937     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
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
8948     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8949     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8950     Remember "2", feature
End Sub

Private Sub Build55()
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
8966     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8986     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8989     doc.ClearSelection2 True
8990     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8991     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8992     Remember "2", feature
8993     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8996     doc.ClearSelection2 True
8997     p = Array(0.05#, 0.06#, 0.022#)
8998     p(2) = FlangeTop(p(2), 2, 1)
8999     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9000     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9009     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9012     doc.ClearSelection2 True
9013     StartSketch "XY", Nothing, 0.0#
9014     p = LocalPoint(0.0#, 0.0#, 0.0#)
9015     q = LocalPoint(0.1#, 0.06#, 0.0#)
9016     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9017     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9019     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9020     EndEntity
9021     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9022     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9023     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9025     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9027     doc.SketchManager.InsertSketch True
9028     Set feature = NewestFeature()
9029     Remember "0", feature
9030     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9033     doc.ClearSelection2 True
9034     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9035     Remember "1", feature
9036     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9039     doc.ClearSelection2 True
9040     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9041     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9042     Remember "2", feature
9043     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9046     doc.ClearSelection2 True
9047     p = Array(0.05#, 0.06#, 0.022#)
9048     p(2) = FlangeTop(p(2), 2, 1)
9049     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9050     Remember "3", feature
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
9071     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9074     doc.ClearSelection2 True
9075     StartSketch "XY", Nothing, 0.0#
9076     p = LocalPoint(0.0#, 0.0#, 0.0#)
9077     q = LocalPoint(0.1#, 0.06#, 0.0#)
9078     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9079     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9081     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9082     EndEntity
9083     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9084     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9085     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9087     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9089     doc.SketchManager.InsertSketch True
9090     Set feature = NewestFeature()
9091     Remember "0", feature
9092     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9095     doc.ClearSelection2 True
9096     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9097     Remember "1", feature
9098     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9101     doc.ClearSelection2 True
9102     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9103     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9104     Remember "2", feature
9105     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9108     doc.ClearSelection2 True
9109     p = Array(0.05#, 0.06#, 0.022#)
9110     p(2) = FlangeTop(p(2), 2, 1)
9111     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9112     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9121     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9124     doc.ClearSelection2 True
9125     StartSketch "XY", Nothing, 0.0#
9126     p = LocalPoint(0.0#, 0.0#, 0.0#)
9127     q = LocalPoint(0.1#, 0.06#, 0.0#)
9128     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9129     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9131     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9132     EndEntity
9133     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9134     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9135     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9137     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9139     doc.SketchManager.InsertSketch True
9140     Set feature = NewestFeature()
9141     Remember "0", feature
9142     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9145     doc.ClearSelection2 True
9146     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9147     Remember "1", feature
9148     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9151     doc.ClearSelection2 True
9152     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9153     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9154     Remember "2", feature
9155     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9158     doc.ClearSelection2 True
9159     p = Array(0.05#, 0.06#, 0.022#)
9160     p(2) = FlangeTop(p(2), 2, 1)
9161     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9162     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9171     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9174     doc.ClearSelection2 True
9175     StartSketch "XY", Nothing, 0.0#
9176     p = LocalPoint(0.0#, 0.0#, 0.0#)
9177     q = LocalPoint(0.1#, 0.06#, 0.0#)
9178     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9179     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9181     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9182     EndEntity
9183     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9184     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9185     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9187     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9189     doc.SketchManager.InsertSketch True
9190     Set feature = NewestFeature()
9191     Remember "0", feature
9192     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9195     doc.ClearSelection2 True
9196     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9197     Remember "1", feature
9198     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9201     doc.ClearSelection2 True
9202     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9203     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9204     Set flangeEdges(0) = segment
9205     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9206     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9207     Set flangeEdges(1) = segment
9208     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9209     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
9210     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9211     Remember "2", feature
9212     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9215     doc.ClearSelection2 True
9216     Set feature = FoldedFlatPattern()
9217     Remember "3", feature
End Sub

Private Sub Build63()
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
9233     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9253     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9256     doc.ClearSelection2 True
9257     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9258     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
9259     Remember "2", feature
End Sub

Private Sub Build64()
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
9275     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9295     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9298     doc.ClearSelection2 True
9299     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9300     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9301     Remember "2", feature
End Sub

Private Sub Build65()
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
9317     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9337     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9340     doc.ClearSelection2 True
9341     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9342     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9343     Remember "2", feature
End Sub

Private Sub Build66()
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
9359     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9379     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9382     doc.ClearSelection2 True
9383     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9384     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9385     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9393     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9396     doc.ClearSelection2 True
9397     StartSketch "XY", Nothing, 0.0#
9398     p = LocalPoint(0.0#, 0.0#, 0.0#)
9399     q = LocalPoint(0.1#, 0.06#, 0.0#)
9400     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9401     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9403     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9404     EndEntity
9405     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9406     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9407     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9409     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9411     doc.SketchManager.InsertSketch True
9412     Set feature = NewestFeature()
9413     Remember "0", feature
9414     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9417     doc.ClearSelection2 True
9418     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9419     Remember "1", feature
9420     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9423     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9425     doc.ClearSelection2 True
9426     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9427     Set feature = BreakCornerFeature(0.003#)
9428     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
9463     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9466     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9468     doc.ClearSelection2 True
9469     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9470     Set feature = BreakCornerFeature(0.005#)
9471     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9479     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9482     doc.ClearSelection2 True
9483     StartSketch "XY", Nothing, 0.0#
9484     p = LocalPoint(0.0#, 0.0#, 0.0#)
9485     q = LocalPoint(0.1#, 0.06#, 0.0#)
9486     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9487     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9489     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9490     EndEntity
9491     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9492     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9493     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9495     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9497     doc.SketchManager.InsertSketch True
9498     Set feature = NewestFeature()
9499     Remember "0", feature
9500     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9503     doc.ClearSelection2 True
9504     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9505     Remember "1", feature
9506     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9509     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9511     doc.ClearSelection2 True
9512     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9513     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9514     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9515     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9516     Set feature = BreakCornerFeature(0.003#)
9517     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9526     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9529     doc.ClearSelection2 True
9530     StartSketch "XY", Nothing, 0.0#
9531     p = LocalPoint(0.0#, 0.0#, 0.0#)
9532     q = LocalPoint(0.1#, 0.06#, 0.0#)
9533     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9534     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9536     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9537     EndEntity
9538     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9539     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9540     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9542     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9544     doc.SketchManager.InsertSketch True
9545     Set feature = NewestFeature()
9546     Remember "0", feature
9547     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9550     doc.ClearSelection2 True
9551     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9552     Remember "1", feature
9553     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9556     doc.ClearSelection2 True
9557     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9558     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9560     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9561     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
9608     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9611     doc.ClearSelection2 True
9612     Set axis1 = WorldAxis(1, 0, 0)
9613     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9615     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9617     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9619     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9620     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9622     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9624     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9625     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9636     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9639     doc.ClearSelection2 True
9640     StartSketch "XY", Nothing, 0.0#
9641     p = LocalPoint(0.0#, 0.0#, 0.0#)
9642     q = LocalPoint(0.1#, 0.06#, 0.0#)
9643     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9644     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9646     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9647     EndEntity
9648     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9649     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9650     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9652     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9654     doc.SketchManager.InsertSketch True
9655     Set feature = NewestFeature()
9656     Remember "0", feature
9657     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9660     doc.ClearSelection2 True
9661     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9662     Remember "1", feature
9663     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9666     doc.ClearSelection2 True
9667     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9668     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9670     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9671     Remember "hole", feature
9672     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9675     doc.ClearSelection2 True
9676     Set axis1 = WorldAxis(1, 0, 0)
9677     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9679     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9681     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9683     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9684     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9686     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9688     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9689     Remember "pattern", feature
9690     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9693     doc.ClearSelection2 True
9694     Set feature = ReferencePlane("YZ", 0.05#)
9695     Remember "4", feature
9696     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9699     doc.ClearSelection2 True
9700     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9702     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9704     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9705     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9707     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9708     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9710     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9712     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9713     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9724     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9727     doc.ClearSelection2 True
9728     StartSketch "XY", Nothing, 0.0#
9729     p = LocalPoint(0.0#, 0.0#, 0.0#)
9730     q = LocalPoint(0.1#, 0.06#, 0.0#)
9731     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9732     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9734     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9735     EndEntity
9736     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9737     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9738     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9742     doc.SketchManager.InsertSketch True
9743     Set feature = NewestFeature()
9744     Remember "0", feature
9745     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9748     doc.ClearSelection2 True
9749     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9750     Remember "1", feature
9751     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9754     doc.ClearSelection2 True
9755     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9756     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9758     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9759     Remember "hole", feature
9760     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9763     doc.ClearSelection2 True
9764     Set axis1 = WorldAxis(1, 0, 0)
9765     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9767     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9769     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9771     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9772     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9774     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9776     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9777     Remember "pattern", feature
9778     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9781     doc.ClearSelection2 True
9782     Set feature = ReferencePlane("YZ", 0.05#)
9783     Remember "4", feature
9784     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9787     doc.ClearSelection2 True
9788     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9790     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9792     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9793     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9795     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9796     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9798     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9800     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9801     Remember "5", feature
9802     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9805     doc.ClearSelection2 True
9806     Set feature = FoldedFlatPattern()
9807     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9813     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9816     doc.ClearSelection2 True
9817     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9818     Set feature = InsertComponent("P01a", "block", transform, True)
9819     Remember "0", feature
9820     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9823     doc.ClearSelection2 True
9824     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9825     Set feature = InsertComponent("P02a", "ring", transform, False)
9826     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9832     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9835     doc.ClearSelection2 True
9836     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9837     Set feature = InsertComponent("P01a", "block", transform, True)
9838     Remember "0", feature
9839     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9842     doc.ClearSelection2 True
9843     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9844     Set feature = InsertComponent("P02a", "ring", transform, False)
9845     Remember "1", feature
9846     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9849     doc.ClearSelection2 True
9850     Set feature = components("block")
9851     Ground feature, False
9852     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9858     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9861     doc.ClearSelection2 True
9862     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9863     Set feature = InsertComponent("P01a", "block", transform, True)
9864     Remember "0", feature
9865     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9868     doc.ClearSelection2 True
9869     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9870     Set feature = InsertComponent("P02a", "ring", transform, False)
9871     Remember "1", feature
9872     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9875     doc.ClearSelection2 True
9876     Set feature = components("ring")
9877     Ground feature, True
9878     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9884     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9887     doc.ClearSelection2 True
9888     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9889     Set feature = InsertComponent("P01a", "block", transform, True)
9890     Remember "0", feature
9891     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9894     doc.ClearSelection2 True
9895     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9896     Set feature = InsertComponent("P02a", "ring", transform, False)
9897     Remember "1", feature
9898     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9901     doc.ClearSelection2 True
9902     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9904     feature.Visible = 0
9905     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9911     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9914     doc.ClearSelection2 True
9915     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9916     Set feature = InsertComponent("P01a", "block", transform, True)
9917     Remember "0", feature
9918     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9921     doc.ClearSelection2 True
9922     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9923     Set feature = InsertComponent("P02a", "ring", transform, False)
9924     Remember "1", feature
9925     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9928     doc.ClearSelection2 True
9929     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9931     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9932     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9938     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9941     doc.ClearSelection2 True
9942     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9943     Set feature = InsertComponent("P01a", "block", transform, True)
9944     Remember "0", feature
9945     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9948     doc.ClearSelection2 True
9949     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9950     Set feature = InsertComponent("P02a", "ring", transform, False)
9951     Remember "1", feature
9952     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9955     doc.ClearSelection2 True
9956     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9958     doc.ClearSelection2 True
9959     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9960     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9961     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9962     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9968     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9971     doc.ClearSelection2 True
9972     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9973     Set feature = InsertComponent("P01a", "block", transform, True)
9974     Remember "0", feature
9975     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9978     doc.ClearSelection2 True
9979     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9980     Set feature = InsertComponent("P02a", "ring", transform, False)
9981     Remember "1", feature
9982     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9985     doc.ClearSelection2 True
9986     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9988     doc.ClearSelection2 True
9989     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9990     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9991     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9992     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9998     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10001     doc.ClearSelection2 True
10002     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10003     Set feature = InsertComponent("P01a", "block", transform, True)
10004     Remember "0", feature
10005     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10008     doc.ClearSelection2 True
10009     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10010     Set feature = InsertComponent("P02a", "ring", transform, False)
10011     Remember "1", feature
10012     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10018     doc.ClearSelection2 True
10019     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10020     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10021     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10022     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10028     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10031     doc.ClearSelection2 True
10032     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10033     Set feature = InsertComponent("P01a", "block", transform, True)
10034     Remember "0", feature
10035     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10038     doc.ClearSelection2 True
10039     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10040     Set feature = InsertComponent("P02a", "ring", transform, False)
10041     Remember "1", feature
10042     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10045     doc.ClearSelection2 True
10046     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10048     doc.ClearSelection2 True
10049     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10050     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10051     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10052     Remember "2", feature
End Sub

Private Sub Build83()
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
10072     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10075     doc.ClearSelection2 True
10076     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10078     doc.ClearSelection2 True
10079     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10080     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10081     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10082     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10088     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10091     doc.ClearSelection2 True
10092     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10093     Set feature = InsertComponent("P01a", "block", transform, True)
10094     Remember "0", feature
10095     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10098     doc.ClearSelection2 True
10099     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10100     Set feature = InsertComponent("P02a", "ring", transform, False)
10101     Remember "1", feature
10102     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10105     doc.ClearSelection2 True
10106     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10108     doc.ClearSelection2 True
10109     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10110     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10111     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10112     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10118     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10121     doc.ClearSelection2 True
10122     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10123     Set feature = InsertComponent("P03a", "P03a", transform, True)
10124     Remember "0", feature
10125     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10128     doc.ClearSelection2 True
10129     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10130     Set feature = InsertComponent("P16a", "P16a", transform, False)
10131     Remember "1", feature
10132     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10135     doc.ClearSelection2 True
10136     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10138     doc.ClearSelection2 True
10139     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10140     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10141     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10142     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10144     doc.ClearSelection2 True
10145     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10146     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10147     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10148     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10154     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10157     doc.ClearSelection2 True
10158     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10159     Set feature = InsertComponent("P03a", "P03a", transform, True)
10160     Remember "0", feature
10161     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10164     doc.ClearSelection2 True
10165     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10166     Set feature = InsertComponent("P16a", "P16a", transform, False)
10167     Remember "1", feature
10168     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10171     doc.ClearSelection2 True
10172     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10174     doc.ClearSelection2 True
10175     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10176     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10177     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10178     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10180     doc.ClearSelection2 True
10181     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10182     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10183     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10184     Remember "2", feature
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
10196     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10199     doc.ClearSelection2 True
10200     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10201     Set feature = InsertComponent("P01a", "P01a", transform, True)
10202     Remember "0", feature
10203     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10206     doc.ClearSelection2 True
10207     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10208     Set feature = InsertComponent("P16a", "P16a", transform, False)
10209     Remember "1", feature
10210     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10213     doc.ClearSelection2 True
10214     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10215     tangentTry = 0
10216     tangentAlign = 1
10217     tangentLog = ""
10218     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10220         doc.ClearSelection2 True
10221         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10222         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10223         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10224         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10225         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10226         If tangentOk Then Exit Do
10227         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10228         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10230         doc.EditUndo2 1
10231         tangentAlign = 1 - tangentAlign
10232         tangentTry = tangentTry + 1
    Loop
10234     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10235     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10236     Remember "2", feature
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
10248     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10251     doc.ClearSelection2 True
10252     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10253     Set feature = InsertComponent("P01a", "P01a", transform, True)
10254     Remember "0", feature
10255     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10258     doc.ClearSelection2 True
10259     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10260     Set feature = InsertComponent("P16a", "P16a", transform, False)
10261     Remember "1", feature
10262     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10265     doc.ClearSelection2 True
10266     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10267     tangentTry = 0
10268     tangentAlign = 0
10269     tangentLog = ""
10270     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10272         doc.ClearSelection2 True
10273         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10274         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10275         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10276         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10277         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10278         If tangentOk Then Exit Do
10279         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10280         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10282         doc.EditUndo2 1
10283         tangentAlign = 1 - tangentAlign
10284         tangentTry = tangentTry + 1
    Loop
10286     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10287     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10288     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10297     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10300     doc.ClearSelection2 True
10301     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10302     Set feature = InsertComponent("P01a", "block", transform, True)
10303     Remember "0", feature
10304     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10307     doc.ClearSelection2 True
10308     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10309     Set feature = InsertComponent("P02a", "ring", transform, False)
10310     Remember "1", feature
10311     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10314     doc.ClearSelection2 True
10315     Set axis1 = WorldAxis(1, 0, 0)
10316     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10318     doc.ClearSelection2 True
10319     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10321     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10323     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10325     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10327     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10329     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10331     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10332     Remember "2", feature
End Sub

Private Sub Build90()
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
10355     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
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
10375     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10376     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10382     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10385     doc.ClearSelection2 True
10386     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10387     Set feature = InsertComponent("P01a", "block", transform, True)
10388     Remember "0", feature
10389     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10392     doc.ClearSelection2 True
10393     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10394     Set feature = InsertComponent("P02a", "ring", transform, False)
10395     Remember "1", feature
10396     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10399     doc.ClearSelection2 True
10400     AddConfigurationState "second", Array("ring"), "master"
10401     Set feature = lastFeature
10402     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10408     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10411     doc.ClearSelection2 True
10412     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10413     Set feature = InsertComponent("P01a", "block", transform, True)
10414     Remember "0", feature
10415     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10418     doc.ClearSelection2 True
10419     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10420     Set feature = InsertComponent("P02a", "ring", transform, False)
10421     Remember "1", feature
10422     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10425     doc.ClearSelection2 True
10426     AddConfigurationState "second", Array("ring"), "second"
10427     Set feature = lastFeature
10428     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10434     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10437     doc.ClearSelection2 True
10438     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10439     Set feature = InsertComponent("P01a", "block", transform, True)
10440     Remember "0", feature
10441     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10444     doc.ClearSelection2 True
10445     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10446     Set feature = InsertComponent("P02a", "ring", transform, False)
10447     Remember "1", feature
10448     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10451     doc.ClearSelection2 True
10452     AddDisplayStateState "View1", Array("ring"), "Default"
10453     Set feature = lastFeature
10454     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10460     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10463     doc.ClearSelection2 True
10464     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10465     Set feature = InsertComponent("P01a", "block", transform, True)
10466     Remember "0", feature
10467     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10470     doc.ClearSelection2 True
10471     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10472     Set feature = InsertComponent("P02a", "ring", transform, False)
10473     Remember "1", feature
10474     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10477     doc.ClearSelection2 True
10478     AddDisplayStateState "View1", Array("ring"), "View1"
10479     Set feature = lastFeature
10480     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10487     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10490     doc.ClearSelection2 True
10491     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10492     Set feature = InsertComponent("P01a", "block", transform, True)
10493     Remember "0", feature
10494     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10497     doc.ClearSelection2 True
10498     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10499     Set feature = InsertComponent("P02a", "ring", transform, False)
10500     Remember "1", feature
10501     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10504     doc.ClearSelection2 True
10505     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10507     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10509     doc.GraphicsRedraw2
10510     Set feature = lastFeature
10511     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10518     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10521     doc.ClearSelection2 True
10522     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10523     Set feature = InsertComponent("P01a", "block", transform, True)
10524     Remember "0", feature
10525     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10528     doc.ClearSelection2 True
10529     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10530     Set feature = InsertComponent("P02a", "ring", transform, False)
10531     Remember "1", feature
10532     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10535     doc.ClearSelection2 True
10536     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10538     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10540     doc.GraphicsRedraw2
10541     Set feature = lastFeature
10542     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10549     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10552     doc.ClearSelection2 True
10553     StartSketch "XZ", Nothing, 0.0#
10554     p = LocalPoint(0.0#, 0.0#, 0.0#)
10555     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10556     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10558     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10559     EndEntity
10560     Require segment, "Sketch entity creation failed"
10561     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10563     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10565     doc.SketchManager.InsertSketch True
10566     Set feature = NewestFeature()
10567     Remember "axis_circle", feature
10568     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10571     doc.ClearSelection2 True
10572     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10573     Remember "curve", feature
10574     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10575     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10577     doc.ClearSelection2 True
10578     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10579     Remember "profile_plane", feature
10580     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10583     doc.ClearSelection2 True
10584     StartSketchOnFeature Ref("profile_plane")
10585     VerifyProfilePlane
10586     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10587     ProfileCentre p
10588     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10589     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10591     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10592     EndEntity
10593     Require segment, "Sketch entity creation failed"
10594     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10595     PierceCircle segment, Ref("curve")
10596     profileCircleRadius = 0.001#
10597     DiagCircleCentre segment
10598     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10602     doc.SketchManager.InsertSketch True
10603     Set feature = NewestFeature()
10604     Remember "profile", feature
10605     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10608     doc.ClearSelection2 True
10609     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10610     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10617     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10620     doc.ClearSelection2 True
10621     StartSketch "XZ", Nothing, 0.0#
10622     p = LocalPoint(0.0#, 0.0#, 0.0#)
10623     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10624     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10626     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10627     EndEntity
10628     Require segment, "Sketch entity creation failed"
10629     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10631     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10633     doc.SketchManager.InsertSketch True
10634     Set feature = NewestFeature()
10635     Remember "axis_circle", feature
10636     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10639     doc.ClearSelection2 True
10640     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10641     Remember "curve", feature
10642     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10645     doc.ClearSelection2 True
10646     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10647     Remember "profile_plane", feature
10648     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10651     doc.ClearSelection2 True
10652     StartSketchOnFeature Ref("profile_plane")
10653     VerifyProfilePlane
10654     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10655     ProfileCentre p
10656     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10657     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10659     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10660     EndEntity
10661     Require segment, "Sketch entity creation failed"
10662     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10663     PierceCircle segment, Ref("curve")
10664     profileCircleRadius = 0.001#
10665     DiagCircleCentre segment
10666     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10670     doc.SketchManager.InsertSketch True
10671     Set feature = NewestFeature()
10672     Remember "profile", feature
10673     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10676     doc.ClearSelection2 True
10677     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10678     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10685     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10688     doc.ClearSelection2 True
10689     StartSketch "XZ", Nothing, 0.0#
10690     p = LocalPoint(0.0#, 0.0#, 0.0#)
10691     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10692     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10694     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10695     EndEntity
10696     Require segment, "Sketch entity creation failed"
10697     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10701     doc.SketchManager.InsertSketch True
10702     Set feature = NewestFeature()
10703     Remember "axis_circle", feature
10704     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10707     doc.ClearSelection2 True
10708     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10709     Remember "curve", feature
10710     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10713     doc.ClearSelection2 True
10714     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10715     Remember "profile_plane", feature
10716     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10719     doc.ClearSelection2 True
10720     StartSketchOnFeature Ref("profile_plane")
10721     VerifyProfilePlane
10722     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10723     ProfileCentre p
10724     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10725     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10727     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10728     EndEntity
10729     Require segment, "Sketch entity creation failed"
10730     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10731     PierceCircle segment, Ref("curve")
10732     profileCircleRadius = 0.001#
10733     DiagCircleCentre segment
10734     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10736     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10738     doc.SketchManager.InsertSketch True
10739     Set feature = NewestFeature()
10740     Remember "profile", feature
10741     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10744     doc.ClearSelection2 True
10745     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10746     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10753     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10756     doc.ClearSelection2 True
10757     StartSketch "XZ", Nothing, 0.0#
10758     p = LocalPoint(0.0#, 0.0#, 0.0#)
10759     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10760     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10762     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10763     EndEntity
10764     Require segment, "Sketch entity creation failed"
10765     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10767     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10769     doc.SketchManager.InsertSketch True
10770     Set feature = NewestFeature()
10771     Remember "axis_circle", feature
10772     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10775     doc.ClearSelection2 True
10776     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10777     Remember "curve", feature
10778     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10781     doc.ClearSelection2 True
10782     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10783     Remember "profile_plane", feature
10784     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10787     doc.ClearSelection2 True
10788     StartSketchOnFeature Ref("profile_plane")
10789     VerifyProfilePlane
10790     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10791     ProfileCentre p
10792     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10793     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10795     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10796     EndEntity
10797     Require segment, "Sketch entity creation failed"
10798     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10799     PierceCircle segment, Ref("curve")
10800     profileCircleRadius = 0.001#
10801     DiagCircleCentre segment
10802     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10804     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10806     doc.SketchManager.InsertSketch True
10807     Set feature = NewestFeature()
10808     Remember "profile", feature
10809     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10812     doc.ClearSelection2 True
10813     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10814     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10821     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10824     doc.ClearSelection2 True
10825     StartSketch "XZ", Nothing, 0.0#
10826     p = LocalPoint(0.0#, 0.0#, 0.0#)
10827     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10828     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10830     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10831     EndEntity
10832     Require segment, "Sketch entity creation failed"
10833     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10835     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10837     doc.SketchManager.InsertSketch True
10838     Set feature = NewestFeature()
10839     Remember "axis_circle", feature
10840     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10843     doc.ClearSelection2 True
10844     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10845     Remember "curve", feature
10846     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10849     doc.ClearSelection2 True
10850     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10851     Remember "profile_plane", feature
10852     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10855     doc.ClearSelection2 True
10856     StartSketchOnFeature Ref("profile_plane")
10857     VerifyProfilePlane
10858     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10859     ProfileCentre p
10860     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10861     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10863     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10864     EndEntity
10865     Require segment, "Sketch entity creation failed"
10866     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10867     PierceCircle segment, Ref("curve")
10868     profileCircleRadius = 0.001#
10869     DiagCircleCentre segment
10870     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10872     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10874     doc.SketchManager.InsertSketch True
10875     Set feature = NewestFeature()
10876     Remember "profile", feature
10877     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10880     doc.ClearSelection2 True
10881     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10882     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10889     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10892     doc.ClearSelection2 True
10893     StartSketch "XZ", Nothing, 0.0#
10894     p = LocalPoint(0.0#, 0.0#, 0.0#)
10895     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10896     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10898     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10899     EndEntity
10900     Require segment, "Sketch entity creation failed"
10901     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10903     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10905     doc.SketchManager.InsertSketch True
10906     Set feature = NewestFeature()
10907     Remember "axis_circle", feature
10908     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10911     doc.ClearSelection2 True
10912     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10913     Remember "curve", feature
10914     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10917     doc.ClearSelection2 True
10918     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10919     Remember "profile_plane", feature
10920     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10923     doc.ClearSelection2 True
10924     StartSketchOnFeature Ref("profile_plane")
10925     VerifyProfilePlane
10926     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10927     ProfileCentre p
10928     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10929     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10931     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10932     EndEntity
10933     Require segment, "Sketch entity creation failed"
10934     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10935     PierceCircle segment, Ref("curve")
10936     profileCircleRadius = 0.001#
10937     DiagCircleCentre segment
10938     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10940     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10942     doc.SketchManager.InsertSketch True
10943     Set feature = NewestFeature()
10944     Remember "profile", feature
10945     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10948     doc.ClearSelection2 True
10949     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10950     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10957     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10960     doc.ClearSelection2 True
10961     StartSketch "XZ", Nothing, 0.0#
10962     p = LocalPoint(0.0#, 0.0#, 0.0#)
10963     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10964     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10966     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10967     EndEntity
10968     Require segment, "Sketch entity creation failed"
10969     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10971     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10973     doc.SketchManager.InsertSketch True
10974     Set feature = NewestFeature()
10975     Remember "axis_circle", feature
10976     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10979     doc.ClearSelection2 True
10980     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10981     Remember "curve", feature
10982     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10985     doc.ClearSelection2 True
10986     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10987     Remember "profile_plane", feature
10988     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10991     doc.ClearSelection2 True
10992     StartSketchOnFeature Ref("profile_plane")
10993     VerifyProfilePlane
10994     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10995     ProfileCentre p
10996     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10997     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10999     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11000     EndEntity
11001     Require segment, "Sketch entity creation failed"
11002     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11003     PierceCircle segment, Ref("curve")
11004     profileCircleRadius = 0.001#
11005     DiagCircleCentre segment
11006     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11008     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11010     doc.SketchManager.InsertSketch True
11011     Set feature = NewestFeature()
11012     Remember "profile", feature
11013     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11016     doc.ClearSelection2 True
11017     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11018     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11025     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11028     doc.ClearSelection2 True
11029     StartSketch "XZ", Nothing, 0.0#
11030     p = LocalPoint(0.0#, 0.0#, 0.0#)
11031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11032     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11034     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11035     EndEntity
11036     Require segment, "Sketch entity creation failed"
11037     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11039     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11041     doc.SketchManager.InsertSketch True
11042     Set feature = NewestFeature()
11043     Remember "axis_circle", feature
11044     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11047     doc.ClearSelection2 True
11048     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
11049     Remember "curve", feature
11050     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11053     doc.ClearSelection2 True
11054     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11055     Remember "profile_plane", feature
11056     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11059     doc.ClearSelection2 True
11060     StartSketchOnFeature Ref("profile_plane")
11061     VerifyProfilePlane
11062     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11063     ProfileCentre p
11064     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11065     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11067     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11068     EndEntity
11069     Require segment, "Sketch entity creation failed"
11070     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11071     PierceCircle segment, Ref("curve")
11072     profileCircleRadius = 0.001#
11073     DiagCircleCentre segment
11074     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11078     doc.SketchManager.InsertSketch True
11079     Set feature = NewestFeature()
11080     Remember "profile", feature
11081     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11084     doc.ClearSelection2 True
11085     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11086     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11095     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11098     doc.ClearSelection2 True
11099     StartSketch "XZ", Nothing, 0.0#
11100     p = LocalPoint(0.0#, 0.0#, 0.0#)
11101     q = LocalPoint(0.04#, 0.0#, 0.0#)
11102     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11103     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11105     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11106     EndEntity
11107     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11109     segment.ConstructionGeometry = False
11110     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11111     p = LocalPoint(0.04#, 0.0#, 0.0#)
11112     q = LocalPoint(0.04#, 0.0#, 0.005#)
11113     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11114     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11116     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11117     EndEntity
11118     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11120     segment.ConstructionGeometry = False
11121     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11122     p = LocalPoint(0.04#, 0.0#, 0.005#)
11123     q = LocalPoint(0.005#, 0.0#, 0.005#)
11124     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11125     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11127     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11128     EndEntity
11129     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11131     segment.ConstructionGeometry = False
11132     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11133     p = LocalPoint(0.005#, 0.0#, 0.005#)
11134     q = LocalPoint(0.005#, 0.0#, 0.03#)
11135     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11136     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11138     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11139     EndEntity
11140     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11142     segment.ConstructionGeometry = False
11143     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11144     p = LocalPoint(0.005#, 0.0#, 0.03#)
11145     q = LocalPoint(0.0#, 0.0#, 0.03#)
11146     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11147     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11149     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11150     EndEntity
11151     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11153     segment.ConstructionGeometry = False
11154     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11155     p = LocalPoint(0.0#, 0.0#, 0.03#)
11156     q = LocalPoint(0.0#, 0.0#, 0.0#)
11157     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11158     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11160     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11161     EndEntity
11162     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11164     segment.ConstructionGeometry = False
11165     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11167     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11169     doc.SketchManager.InsertSketch True
11170     Set feature = NewestFeature()
11171     Remember "0", feature
11172     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11175     doc.ClearSelection2 True
11176     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11178     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11180     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11181     Remember "1", feature
11182     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11185     doc.ClearSelection2 True
11186     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11187     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11189     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11190     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
11195     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11198     doc.ClearSelection2 True
11199     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11200     Set feature = doc
11201     Remember "0", feature
End Sub
