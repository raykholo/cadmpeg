Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.23.5 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.23.5"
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
164     On Error GoTo Fatal
165     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
167     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
169     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
171     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
172         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
173             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
175             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
179     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
180     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
182     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
184     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
185     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
187     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
189     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
190     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
192     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
194     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
195     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
197     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
199     revision = app.RevisionNumber()
200     pieces = Split(revision, ".")
201     swMajor = CLng(pieces(0))
202     version = CStr(CLng(pieces(0)) + 1992)
203     build = "0"
204     If UBound(pieces) > 0 Then
205         build = pieces(1)
206         For i = 2 To UBound(pieces)
207             build = build & "-" & pieces(i)
        Next i
    End If
210     target = OUTPUT_FOLDER
211     Set fs = CreateObject("Scripting.FileSystemObject")
212     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
215         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
217         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
220     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
222     folder = fs.BuildPath(target, root)
223     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
225     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
226         attempt = attempt + 1
227         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
229         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
232     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
234     oldStep = app.GetUserPreferenceIntegerValue(78)
235     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
237     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
238     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
240     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
241     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
242     Set skipBuilt = CreateObject("Scripting.Dictionary")
243     runBuild = build
244     runVersion = version
245     ScanCrashes target, root, folder, version, build
246     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
247         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
249         FindBuilt target, root, version, build
250         ResolveSkips folder
    End If
252     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
254         If skipBuilt.Exists(DesignId(i)) Then
255             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
257             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
260     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
262     Set shellApp = CreateObject("WScript.Shell")
263     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
267     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
268     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
269     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
271     AppendLog folder, "setup", "finish", 0, 0, finishText
272     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
273     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
276     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
277     On Error Resume Next
278     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
279     Resume Cleanup
Cleanup:
281     On Error Resume Next
282     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
284     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
285     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
286     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
288     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
289     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
290     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
292     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
293     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
294     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
296     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
297     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
298     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
300     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
301     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
302     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
303     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
305     If Len(finalMessage) > 0 Then
306         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
310         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
311         Err.Clear
312         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
317     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
322     noun = "recipes"
323     If total = 1 Then noun = "recipe"
324     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
325     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
335     On Error GoTo Failed
336     Set doc = Nothing
337     Set loadedDocs = Nothing
338     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
339     attemptErrorsSaved = False
340     started = Timer
341     identity = DesignId(index)
342     currentIdentity = identity
343     Set mitigations = CreateObject("Scripting.Dictionary")
344     Set primaryFailures = CreateObject("Scripting.Dictionary")
345     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
346     matrixLogged = False
347     drivenCount = 0
348     Set widthDimension = Nothing
349     apiInputs = "": callInputs = ""
350     stepLabel = identity & ": preflight"
351     status = "failed"
352     files = "[]"
353     currentFolder = folder
354     message = Unsupported(index)
355     If Len(message) = 0 Then message = MissingDependency(index, folder)
356     If Len(message) = 0 Then message = VersionGate(index, major)
357     If major < 26 Then message = "needs SolidWorks 2018+"
358     If Len(message) > 0 Then
359         status = "not_scripted"
360         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
363     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
364         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
365         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
366         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
368         AttemptDesign index, folder, True
369         ClearMarker folder
370         status = "ok"
371         files = attemptFiles
    Else
373         RunProbes index, folder, started, status, message, files
    End If
375     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
378     ClearMarker folder
379     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
380     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
381     status = "failed"
382     files = "[]"
383     Resume Finished
Finished:
385     On Error GoTo ReportFailed
386     priorRows = resultRows
387     If Len(priorRows) > 0 Then priorRows = priorRows & ","
388     GoSub PersistRow
389     On Error GoTo CleanupFailed
390     EndEntity
391     If status <> "ok" Then
392         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
394         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
396         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
398         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
400         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
402         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
404     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
406         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
408         app.CloseDoc doc.GetTitle()
    End If
410     Set doc = Nothing
411     If Not loadedDocs Is Nothing Then
412         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
414             app.CloseDoc CStr(title)
        Next title
    End If
417     Set loadedDocs = Nothing
418     On Error GoTo ReportFailed
419     GoSub PersistRow
420     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
421     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
424     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
425     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
426     status = "failed"
427     files = "[]"
428     GoSub PersistRow
429     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
432     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
434     elapsed = Timer - started
435     If elapsed < 0 Then elapsed = elapsed + 86400#
436     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
440     If CandidateCount(index) > 0 And status <> "not_scripted" Then
441         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
443     resultRow = resultRow & "}"
444     resultRows = priorRows & resultRow
445     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
446     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
451     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
453     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
455     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
457     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
459     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
461     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
463     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
469     i = 1
470     Do While i <= Len(row)
471         c = Mid$(row, i, 1)
472         If c = "{" Then
473             depth = depth + 1
        ElseIf c = "}" Then
475             depth = depth - 1
        ElseIf c = Chr$(34) Then
477             token = ""
478             i = i + 1
479             Do While i <= Len(row)
480                 c = Mid$(row, i, 1)
481                 If c = "\" Then
482                     i = i + 1
483                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
485                     Exit Do
                Else
487                     token = token & c
                End If
489                 i = i + 1
            Loop
491             j = i + 1
492             Do While j <= Len(row) And Mid$(row, j, 1) = " "
493                 j = j + 1
            Loop
495             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
496             If isKey And token = key Then
497                 j = j + 1
498                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
499                     j = j + 1
                Loop
501                 If Mid$(row, j, 1) = Chr$(34) Then
502                     j = j + 1
503                     Do While j <= Len(row)
504                         c = Mid$(row, j, 1)
505                         If c = "\" Then
506                             j = j + 1
507                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
509                             Exit Do
                        Else
511                             JsonRowValue = JsonRowValue & c
                        End If
513                         j = j + 1
                    Loop
                End If
516                 Exit Function
            End If
        End If
519         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
527     Set fs = CreateObject("Scripting.FileSystemObject")
528     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
530     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
532         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
534             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
535                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
537                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
538                 depth = 0: inString = False
539                 For i = 1 To Len(text)
540                     c = Mid$(text, i, 1)
541                     If inString Then
542                         If c = "\" Then
543                             i = i + 1
                        ElseIf c = Chr$(34) Then
545                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
548                         inString = True
                    ElseIf c = "{" Then
550                         depth = depth + 1
551                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
553                         depth = depth - 1
554                         If depth = 0 Then
555                             row = Mid$(text, start, i - start + 1)
556                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
558                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
565     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
572     shown = IIf(Len(candidate) > 0, candidate, "-")
573     channel = FreeFile
574     Open folder & "\inprogress.txt" For Output As #channel
575     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
576     Close #channel
577     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
582     On Error Resume Next
583     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
585     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
586     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
595     Set crashedUnits = CreateObject("Scripting.Dictionary")
596     Set fs = CreateObject("Scripting.FileSystemObject")
597     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
599     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
601         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
603             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
605             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
606             found = False
    stepLabel = currentIdentity & ": FileExists"
608             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
610                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
612                 fs.MoveFile markerPath, knownPath
613                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
615                 fresh = False: found = True
            End If
617             If found Then
618                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
619                 channel = FreeFile
620                 Open knownPath For Input As #channel
621                 Do While Not EOF(channel)
622                     Line Input #channel, textLine
623                     fields = Split(textLine, vbTab)
624                     If UBound(fields) >= 1 Then
625                         sameBuild = True
626                         If UBound(fields) >= 3 Then
627                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
629                         If UBound(fields) >= 4 Then
630                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
633                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
634                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
636                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
637                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
639                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
643                 Close #channel
            End If
        End If
    Next sub1
647     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
653     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
655         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
657     If found = 0 Then
658         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
659         Exit Sub
    End If
661     Do
662         changed = False
663         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
665             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
666                 parts = Split(DependencyIds(i), ",")
667                 For k = 0 To UBound(parts)
668                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
670                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
672                         skipBuilt.Remove dependency
673                         rebuilt = rebuilt & " " & dependency
674                         found = found - 1
675                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
681     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
682     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
686     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
691     currentIdentity = identity
692     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
694     If Len(resultRows) > 0 Then resultRows = resultRows & ","
695     resultRows = resultRows & row
696     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
697     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
702     needle = """status"":" & Quote(status) & ",""error"""
703     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
711     identity = currentIdentity
712     BeginUnit folder, identity, probeCandidate
713     matrixLogged = False
714     drivenCount = 0
715     Set widthDimension = Nothing
716     probeNote = ""
717     Set refs = CreateObject("Scripting.Dictionary")
718     Set components = CreateObject("Scripting.Dictionary")
719     Set stateChecks = New Collection
720     Set loadedDocs = New Collection
721     Set lastFeature = Nothing
722     If IsDrawing(index) Then
723         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
725         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
727         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
728         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
729         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
731         loadedDocs.Add model.GetTitle()
    Else
733         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
736     Set doc = app.NewDocument(template, 0, 0#, 0#)
737     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
739     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
741     attemptOldErrors = doc.ShowFeatureErrorDialog
742     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
744     doc.ShowFeatureErrorDialog = False
745     BuildDesign index
746     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
748         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
750     VerifyEquations
751     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
752     Set fs = CreateObject("Scripting.FileSystemObject")
753     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
754     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
755     attemptFiles = "[]"
756     If Not saveResult Then Exit Sub
757     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
759     SaveFile fs.BuildPath(folder, native)
760     If IsDrawing(index) Then
761         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
763         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
765         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
767         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
770     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
772         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
774         app.CloseDoc doc.GetTitle()
775         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
777         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
779     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
785     On Error GoTo Failed
786     helixStartKnown = False
787     helixEndKnown = False
788     AttemptDesign index, folder, saveResult
789     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
792     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
793     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
799     On Error GoTo Failed
800     If doc Is Nothing Then entityModeSaved = False
801     EndEntity
802     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
804         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
806         app.CloseDoc doc.GetTitle()
    End If
808     Set doc = Nothing
809     attemptErrorsSaved = False
810     If Not loadedDocs Is Nothing Then
811         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
813             app.CloseDoc CStr(title)
        Next title
    End If
816     Set loadedDocs = Nothing
817     Exit Sub
Failed:
819     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
820     Set doc = Nothing
821     Set loadedDocs = Nothing
822     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
827     Set fs = CreateObject("Scripting.FileSystemObject")
828     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
830         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
836     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
837     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
838     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
847     count = CandidateCount(index)
848     probesJson = ""
849     probeKept = ""
850     status = "failed"
851     For k = 1 To count
852         itemName = CandidateName(index, k)
853         elapsed = Timer - started
854         If elapsed < 0 Then elapsed = elapsed + 86400#
855         If kept And elapsed > PROBE_SECONDS Then
856             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
857             entry = ProbeEntry(itemName, False, failure, "")
858             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
860             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
861             entry = ProbeEntry(itemName, False, failure, "")
862             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
863             If Len(summary) > 0 Then summary = summary & " | "
864             summary = summary & itemName & ": " & failure
        Else
866             probeCandidate = itemName
867             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
869                 Set mitigations = CreateObject("Scripting.Dictionary")
870                 Set primaryFailures = CreateObject("Scripting.Dictionary")
871                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
873             failure = TryAttempt(index, folder, Not kept)
874             ReleaseAttempt folder
875             ClearMarker folder
876             probeCandidate = ""
877             If Len(failure) = 0 Then
878                 entry = ProbeEntry(itemName, True, "", probeNote)
879                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
880                 If Not kept Then
881                     kept = True
882                     probeKept = Left$(itemName, 60)
883                     files = attemptFiles
884                     Set keptMitigations = mitigations
885                     Set keptPrimary = primaryFailures
886                     Set keptFallback = fallbackSuccesses
                End If
            Else
889                 entry = ProbeEntry(itemName, False, failure, probeNote)
890                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
891                 If Len(summary) > 0 Then summary = summary & " | "
892                 summary = summary & itemName & ": " & failure
893                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
896         If k <= 20 Then
897             If Len(probesJson) > 0 Then probesJson = probesJson & ","
898             probesJson = probesJson & entry
        End If
    Next k
901     If kept Then
902         status = "ok"
903         Set mitigations = keptMitigations
904         Set primaryFailures = keptPrimary
905         Set fallbackSuccesses = keptFallback
    Else
907         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
914     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
915     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
920     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
922     TryTopologySelect = topology.Select4(appendSelection, data)
923     Exit Function
Failed:
925     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
930     If swMajor < 34 And Not always Then Exit Sub
931     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
932     mitigations(itemName) = mitigations(itemName) + 1
933     If primaryFailed Then
934         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
935         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
936         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
942     For Each itemName In mitigations.Keys
943         If Len(entries) > 0 Then entries = entries & " "
944         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
945         If primaryFailures.Exists(itemName) Then
946             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
949     If Len(entries) = 0 Then entries = "none"
950     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
955     For Each itemName In mitigations.Keys
956         If Len(entries) > 0 Then entries = entries & ","
957         counts = "{""count"":" & CStr(mitigations(itemName))
958         If primaryFailures.Exists(itemName) Then
959             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
961         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
963     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
968     channel = FreeFile
969     Open folder & "\FixtureBuilder.log" For Append As #channel
970     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
973     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
978     Set fs = CreateObject("Scripting.FileSystemObject")
979     If Len(tried) > 0 Then tried = tried & "; "
980     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
982     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
989     Set fs = CreateObject("Scripting.FileSystemObject")
990     Select Case kind
        Case "part"
992             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
994             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
996             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
998     If Len(override) > 0 Then
999         candidate = TryTemplate(override, tried)
1000         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1003     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1004     If Len(defaultTemplate) > 0 Then
1005         candidate = TryTemplate(defaultTemplate, tried)
1006         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
1009     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
1011     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
1013     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1015     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1017     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1019     extension = fs.GetExtensionName(filename)
1020     For Each folder In Split(folders, ";")
1021         folder = Trim$(CStr(folder))
1022         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1024             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1025             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1027             match = fs.BuildPath(folder, "*." & extension)
1028             If Len(tried) > 0 Then tried = tried & "; "
1029             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1031             If fs.FolderExists(folder) Then
1032                 match = Dir$(match)
1033                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1035                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1036                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1037                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1042     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1046     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1052     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1053     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1059     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1061     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1063     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1065     Set manager = doc.Extension.CustomPropertyManager("")
1066     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1068         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1070         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1073     configs = doc.GetConfigurationNames()
1074     If Not IsEmpty(configs) Then
1075         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1077             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1078             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1080                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1082                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1090     text = Replace(text, "\", "\\")
1091     text = Replace(text, Chr$(34), "\" & Chr$(34))
1092     text = Replace(text, vbCr, "\r")
1093     text = Replace(text, vbLf, "\n")
1094     text = Replace(text, vbTab, "\t")
1095     For code = 0 To 31
1096         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1098     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1103     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1104     Set regex = CreateObject("VBScript.RegExp")
1105     regex.Global = True
1106     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1107     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1112     Set stream = CreateObject("ADODB.Stream")
1113     stream.Type = 2
1114     stream.Charset = "utf-8"
1115     stream.Open
1116     stream.WriteText text
1117     stream.Position = 0
1118     stream.Type = 1
1119     stream.Position = 3
1120     Set binaryStream = CreateObject("ADODB.Stream")
1121     binaryStream.Type = 1
1122     binaryStream.Open
1123     stream.CopyTo binaryStream
1124     binaryStream.SaveToFile path, 2
1125     binaryStream.Close
1126     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1130     If itemName = "last" Then
1131         Set Ref = lastFeature
    Else
1133         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1138     Require feature, "Feature API returned no feature"
1139     Set lastFeature = feature
1140     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1142     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1146     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1150     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1156     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1158     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1160     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1163     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1165     If TypeOf entity Is SldWorks.SketchSegment Then
1166         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1168         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1170         Set topology = entity
1171         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1175             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1176             selected = TryTopologySelect(topology, appendSelection, data)
1177             afterSelect = before
1178             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1180                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1181                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1182                 If Select4Grew(appendSelection, before, afterSelect) Then
1183                     RecordMitigation "select4-false-but-selected", True
1184                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1185                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1190             selected = topology.Select4(appendSelection, data)
        End If
1192         If Not selected Then
1193             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1194             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1196             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1197                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1199             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1207     If appendSelection Then
1208         Select4Grew = (after = before + 1)
    Else
1210         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1219     If Not appendSelection Then Exit Function
1220     RecordMitigation "multiselect2-append-count", True
1221     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1222     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1223     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1224     If after <> before + 1 Then Exit Function
1225     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1226     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1232     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1233     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1234     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1235     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1242     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1244     bodies = PartDocument(doc).GetBodies2(0, False)
1245     If Not IsEmpty(bodies) Then
1246         For Each body In bodies
1247             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1249                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1252                 entities = body.GetEdges()
            End If
1254             If Not IsEmpty(entities) Then
1255                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1257                     closeFlag = entity.GetClosestPointOn(x, y, z)
1258                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1259                     matches = False
1260                     If distance <= 0.0000001 ^ 2 Then
1261                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1263                             normal = entity.Normal
1264                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1267                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1269                             tangent = curve.Evaluate2(closeFlag(3), 1)
1270                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1271                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1274                     If matches Then
1275                         count = count + 1
1276                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1282     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1288     doc.ClearSelection2 True
1289     If Not face Is Nothing Then
1290         sketchPlane = "face"
1291         Pick face, False, 0
    Else
1293         sketchPlane = plane
1294         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1296         Set feature = doc.FirstFeature()
1297         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1299             If feature.GetTypeName2() = "RefPlane" Then
1300                 If count = wanted Then Exit Do
1301                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1304             Set feature = feature.GetNextFeature()
        Loop
1306         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1308         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1309         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1311             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1312             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1314             doc.ClearSelection2 True
1315             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1317             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1321     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1323     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1328     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1330     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1331     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1332     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1334     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1336     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1337     Require active, "Assembly activation failed"
1338     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1340     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1341     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1343     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1344     Set components(itemName) = component
1345     Ground component, grounded
1346     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1351     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1353     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1354     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1356         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1359         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1365     Set assemblyDoc = doc
1366     On Error GoTo Failed
1367     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1369     Set doc = component.GetModelDoc2()
1370     Require doc, "Component model is not loaded"
1371     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1372     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1374     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1375     Require ComponentGeom, "Component entity mapping failed"
1376     Exit Function
Failed:
1378     message = "(line " & CStr(Erl) & "): " & Err.Description
1379     Set doc = assemblyDoc
1380     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1388     If Left$(probeCandidate, 4) <> "face" Then
1389         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1390         Exit Function
    End If
1392     Set assemblyDoc = doc
1393     On Error GoTo Failed
1394     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1396     Set doc = component.GetModelDoc2()
1397     Require doc, "Component model is not loaded"
1398     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1399     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1401     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1403     faces = edge.GetTwoAdjacentFaces2()
1404     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1405     For i = LBound(faces) To UBound(faces)
1406         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1408         normal = face.Normal
1409         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1411         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1412             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1413             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1415                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1416                 Exit For
            End If
        End If
    Next i
1420     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1421     Exit Function
Failed:
1423     message = "(line " & CStr(Erl) & "): " & Err.Description
1424     Set doc = assemblyDoc
1425     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1430     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1434     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1440     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1441     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1445         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1447         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1448         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1449         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1450         upper = 0#
1451         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1453         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1454         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1457     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1458     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1468     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1470     bodies = PartDocument(doc).GetBodies2(0, False)
1471     If Not IsEmpty(bodies) Then
1472         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1474             entities = body.GetFaces()
1475             If Not IsEmpty(entities) Then
1476                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1478                     closeFlag = entity.GetClosestPointOn(x, y, z)
1479                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1481                         Set surface = entity.GetSurface()
1482                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1484                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1486                                 params = surface.CylinderParams
1487                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1488                                 If length > 0 Then
1489                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1490                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1491                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1492                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1493                                     If size > 0.000000001 Then
1494                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1495                                             count = count + 1
1496                                             Set CylinderFace = entity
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
1507     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1512     Set assemblyDoc = doc
1513     On Error GoTo Failed
1514     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1516     Set doc = component.GetModelDoc2()
1517     Require doc, "Component model is not loaded"
1518     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1519     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1521     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1522     Require ComponentCylinderGeom, "Component entity mapping failed"
1523     Exit Function
Failed:
1525     message = "(line " & CStr(Erl) & "): " & Err.Description
1526     Set doc = assemblyDoc
1527     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1536     box = component.GetBox(False, False)
1537     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1538     If nx <> 0 Then
1539         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1541         index = 1: sign = ny: plane = py
    Else
1543         index = 2: sign = nz: plane = pz
    End If
1545     a = sign * (box(index) - plane)
1546     b = sign * (box(index + 3) - plane)
1547     low = a: high = b
1548     If b < a Then
1549         low = b: high = a
    End If
1551     centre = (low + high) / 2
1552     If wantOutside Then
1553         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1555         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1557     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1564     Set surface = entity.GetSurface()
1565     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1567     params = surface.CylinderParams
1568     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1569     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1574     For Each item In values
1575         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1581     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1583     For Each key In components.Keys
1584         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1586         map(CStr(key)) = CStr(component.Name2)
    Next key
1588     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1599     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1600         RecordMitigation "showconfiguration-already-active", False, True
1601         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1604     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1606     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1607     If nowActive = configName Then
1608         If Not shown Then
1609             RecordMitigation "showconfiguration-false-but-active", True, True
1610             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1612         Exit Sub
    End If
1614     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1623     Set configManager = doc.ConfigurationManager
1624     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1626     existing = doc.GetConfigurationNames()
1627     If Not IsEmpty(existing) Then
1628         For Each item In existing
1629             If Len(names) > 0 Then names = names & ", "
1630             names = names & CStr(item)
1631             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1635     Set config = configManager.ActiveConfiguration
1636     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1638     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1641     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1642     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1644     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1646     If config.Name <> configName Then
1647         RecordMitigation "configuration-activate-after-add", True, True
1648         ActivateConfiguration doc, configName, "the new configuration"
1649         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1651     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1654         instance = CStr(components(CStr(item)).Name2)
1655         statuses = ""
1656         For attempt = 0 To 1
1657             If attempt = 1 Then
1658                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1660                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1663             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1665             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1666             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1667             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1669             status = component.SetSuppression2(0)
1670             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1671             If status = swSuppressionChangeOk Then
1672                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1673                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1674                 Exit For
            End If
        Next attempt
1677         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1679     wanted = master
1680     If requestedActive <> "master" Then wanted = configName
1681     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1683     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1685     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1686     Set entry = CreateObject("Scripting.Dictionary")
1687     entry("kind") = "configuration"
1688     entry("master") = master
1689     entry("name") = configName
1690     entry("active") = wanted
1691     entry("targets") = targets
1692     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1694     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1702     Set configManager = doc.ConfigurationManager
1703     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1705     Set config = configManager.ActiveConfiguration
1706     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1708     states = config.GetDisplayStates()
1709     If Not IsEmpty(states) Then
1710         For Each item In states
1711             If Len(names) > 0 Then names = names & ", "
1712             names = names & CStr(item)
1713             defaultState = CStr(item)
1714             count = count + 1
        Next item
    End If
1717     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1718     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1720     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1722     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1723     For Each item In targets
1724         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1726         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1728         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1730             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1732             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1734             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1735             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1738     wanted = defaultState
1739     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1741     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1742     Set entry = CreateObject("Scripting.Dictionary")
1743     entry("kind") = "display_state"
1744     entry("default") = defaultState
1745     entry("name") = stateName
1746     entry("active") = wanted
1747     entry("targets") = targets
1748     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1750     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1755     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1757     everyComponent = AssemblyDocument(model).GetComponents(True)
1758     If Not IsEmpty(everyComponent) Then
1759         For Each item In everyComponent
1760             Set component = item
    stepLabel = currentIdentity & ": Name2"
1762             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1765     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1773     existing = model.GetConfigurationNames()
1774     For Each item In existing
1775         If Len(names) > 0 Then names = names & ", "
1776         names = names & CStr(item)
1777         count = count + 1
1778         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1780     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1782     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1784     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1786     active = config.Name
1787     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1788     Set instanceMap = entry("components")
1789     For Each item In existing
1790         ActivateConfiguration model, CStr(item), "saved configuration"
1791         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1793         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1795             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1796             Set component = parts(CStr(instanceMap(label)))
1797             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1799             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1802     ActivateConfiguration model, active, "saved configuration (reactivating)"
1803     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1808     Set parts = SavedComponents(model)
1809     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1811     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1813         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1814         Set component = parts(CStr(instanceMap(label)))
1815         expected = swComponentVisible
1816         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1818         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1826     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1828     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1830     states = config.GetDisplayStates()
1831     For Each item In states
1832         If Len(names) > 0 Then names = names & ", "
1833         names = names & CStr(item)
1834         count = count + 1
1835         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1837     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1839     CheckVisibility model, entry, CStr(entry("active"))
1840     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1842         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1843         CheckVisibility model, entry, CStr(item)
    Next item
1845     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1852     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1853     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1854     Require model, "The saved assembly could not be reopened to read its states back"
1855     On Error GoTo Failed
1856     For Each entry In stateChecks
1857         If Len(report) > 0 Then report = report & "; "
1858         If CStr(entry("kind")) = "configuration" Then
1859             report = report & ReadBackConfiguration(model, entry)
        Else
1861             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1865     app.CloseDoc model.GetTitle()
1866     CheckSavedStates = "saved file read back: " & report
1867     Exit Function
Failed:
1869     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1871     app.CloseDoc model.GetTitle()
1872     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1877     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1879     Set feature = doc.FirstFeature()
1880     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1882         If feature.GetTypeName2() = "RefPlane" Then
1883             If count = wanted Then Exit Do
1884             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1887         Set feature = feature.GetNextFeature()
    Loop
1889     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1891     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1893     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1894     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1896         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1897         Require feature, "Reference plane failed"
1898         Set feature = NewestFeature()
    End If
1900     Require feature, "Reference plane failed"
1901     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1907     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1909     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1911     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1912     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1914     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1916     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1918     doc.ClearSelection2 True
1919     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1921     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1922     Set WorldAxis = NewestFeature()
1923     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1929     Set vertex = edge.GetStartVertex()
1930     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1932     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1934     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1935     For i = 0 To 1
1936         Set vertex = vertices(i)
1937         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1939         point = vertex.GetPoint()
1940         If PointDistance(point, startPoint) <= 0.0000001 Then
1941             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1943             radii(i) = endRadius
        Else
1945             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1948     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1949     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1953     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1959     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1960     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1962     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1967     ReDim result(LBound(values) To UBound(values))
1968     For i = LBound(values) To UBound(values)
1969         result(i) = CDbl(values(i))
    Next i
1971     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1976     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1978     Set point = app.GetMathUtility().CreatePoint(coordinates)
1979     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1981     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1983     Set point = point.MultiplyTransform(sketchTransform)
1984     Require point, "Math point transform failed"
1985     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1988         values = point.ArrayData
1989         RecordMitigation "arraydata-copy-always"
1990         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1991             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1993             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1997         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
2008     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
2009     matrix = TransformValues(sketchTransform)
2010     If Not MatrixUsable(matrix) Then Exit Function
2011     localValues = MatrixPoint(matrix, x, y, z)
2012     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
2013     RecordMitigation "localpoint-arraydata-mismatch"
2014     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2017     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2026     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2027     If planar Then
2028         mapped = PlaneMap(x, y, z)
2029         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2030             RecoverLocalPoint = mapped
2031             Exit Function
        End If
    End If
2034     RecordMitigation "localpoint-zero-detected"
2035     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2036     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2037     If Not matrixLogged Then
2038         If IsArray(matrix) Then
2039             note = note & " matrix=" & NumberList(matrix)
        Else
2041             note = note & " matrix=unavailable"
        End If
2043         matrixLogged = True
    End If
2045     If MatrixUsable(matrix) Then
2046         localValues = MatrixPoint(matrix, x, y, z)
2047         If planar Then
2048             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2049                 RecordMitigation "localpoint-matrix-mismatch"
2050                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2051                 localValues = Empty
            End If
        End If
2054         If IsArray(localValues) Then
2055             RecordMitigation "localpoint-matrix"
2056             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2057             RecoverLocalPoint = localValues
2058             Exit Function
        End If
    End If
2061     If planar Then
2062         RecordMitigation "localpoint-planemap"
2063         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2064         RecoverLocalPoint = mapped
2065         Exit Function
    End If
2067     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2068     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2074     On Error GoTo Failed
2075     TransformValues = sketchTransform.ArrayData
2076     Exit Function
Failed:
2078     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2084     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2094     If Not IsArray(matrix) Then Exit Function
2095     first = LBound(matrix)
2096     If UBound(matrix) - first < 12 Then Exit Function
2097     For i = 0 To 12
2098         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2100     For i = 0 To 2
2101         For j = 0 To 2
2102             dot = 0#
2103             For k = 0 To 2
2104                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2106             expected = 0#
2107             If i = j Then expected = 1#
2108             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2111     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2117     first = LBound(matrix)
2118     scaleFactor = CDbl(matrix(first + 12))
2119     For j = 0 To 2
2120         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2122     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2127     For i = LBound(values) To UBound(values)
2128         If i > LBound(values) Then text = text & ","
2129         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2131     NumberList = text
End Function

Private Sub BeginEntity()
2135     If swMajor < 34 Then Exit Sub
2136     oldAddToDB = doc.SketchManager.AddToDB
2137     entityModeSaved = True
2138     doc.SketchManager.AddToDB = True
2139     RecordMitigation "addtodb-always"
2140     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2144     If Not entityModeSaved Then Exit Sub
2145     doc.SketchManager.AddToDB = oldAddToDB
2146     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2154     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2156     Set display = doc.AddDimension2(x, y, z)
2157     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2159     Set value = display.GetDimension2(0)
2160     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2162     value.SystemValue = size
2163     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2170     Set equations = doc.GetEquationMgr()
2171     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2173     index = equations.Add2(equations.GetCount(), text, True)
2174     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2180     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2182     text = """" & target.FullName & """ = " & rightSide
2183     AddEquation text
2184     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2185     Set drivenDimensions(drivenCount) = target
2186     drivenExpected(drivenCount) = expected
2187     drivenLabels(drivenCount) = label & ": " & text
2188     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2193     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2195         measured = drivenDimensions(i).SystemValue
2196         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2204     Set feature = doc.FeatureByPositionReverse(0)
2205     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2207         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2209     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2215     Set feature = doc.FirstFeature()
2216     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2218         If feature.GetTypeName2() = wanted Then
2219             Set FindFeature = feature
2220             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2223         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2229     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2230     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2236     bodies = SolidBodies()
2237     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2239         properties = body.GetMassProperties(1#)
2240         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2242     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2248     bodies = SolidBodies()
2249     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2251         properties = body.GetMassProperties(1#)
2252         total = total + CDbl(properties(LBound(properties) + 3))
2253         For i = 0 To 2
2254             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2257     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2258     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2265     direction(axisIndex) = side
2266     bodies = SolidBodies()
2267     first = True
2268     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2270         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2271         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2276         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2277         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2283     measured = MeasuredVolume()
2284     tolerance = 0.0001 * Abs(expected)
2285     If tolerance < 0.05 Then tolerance = 0.05
2286     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2287     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2292     measured = MeasuredExtreme(axisIndex, side)
2293     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2294     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2295     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2300     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2301     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2302     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2307     Set feature = FindFeature("SheetMetal")
2308     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2310     Set sheetData = feature.GetDefinition()
2311     Require sheetData, "Sheet-Metal feature data unavailable"
2312     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2317             Set allowance = sheetData.GetCustomBendAllowance()
2318             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2320             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2322             measured = allowance.KFactor
    End Select
2324     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2325     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2329     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2330     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2336     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2338         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2339         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2341         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2343         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2348     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2349     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2359     baseRoute = ""
2360     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2361     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2362     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2364     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2365     If Not feature Is Nothing Then
2366         baseRoute = "insert"
2367         Set BaseFlangeFeature = feature
2368         Exit Function
    End If
2370     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2374     RecordMitigation "baseflange-doc-example", True, True
2375     PrepareBaseFlange profileFeature, kFactor, False
2376     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2378     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2379     If Not feature Is Nothing Then
2380         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2382         Set sheet = FindFeature("SheetMetal")
2383         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2385         Set sheetData = sheet.GetDefinition()
2386         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2388         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2390         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2392         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2394         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2396         sheetData.ReleaseSelectionAccess
2397         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2398         baseRoute = "insert"
2399         Set BaseFlangeFeature = feature
2400         Exit Function
    End If
2402     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2404     RecordMitigation "baseflange-featuredata", True, True
2405     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2406     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2408     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2409     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2411     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2413     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2416     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2418         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2420         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2423         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2426     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2428     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2430     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2432     Set feature = doc.FeatureManager.CreateFeature(baseData)
2433     If Not feature Is Nothing Then
2434         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2435         baseRoute = "featuredata"
2436         Set BaseFlangeFeature = feature
2437         Exit Function
    End If
2439     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2440     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2446     Set flange = FindFeature("SMBaseFlange")
2447     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2449     Set baseFlangeData = flange.GetDefinition()
2450     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2452     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2453     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2455         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2457         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2460         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2462         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2465     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2467     baseFlangeData.ReleaseSelectionAccess
2468     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2469     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2474     near = MeasuredExtreme(axisIndex, -side)
2475     far = MeasuredExtreme(axisIndex, side)
2476     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2477         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2479         BaseFlangeSide = "wrong"
    Else
2481         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2486     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2491     doc.EditUndo2 1
2492     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2501     Set profileFeature = lastFeature
2502     Require profileFeature, "Base flange profileFeature sketch missing"
2503     origin = planeOffset * 1000#
2504     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2506     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2507     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2508     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2509     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2511         RecordMitigation "baseflange-thicken-reverse", True, True
2512         BaseFlangeUndo
2513         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2514         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2515         If verdict = "ok" Then
2516             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2518             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2521             RecordMitigation "baseflange-reverse-direction", True, True
2522             BaseFlangeUndo
2523             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2524             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2525             If verdict = "ok" Then
2526                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2528                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2531                 RecordMitigation "baseflange-modify-reverse", True, True
2532                 BaseFlangeUndo
2533                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2534                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2535                 For Each member In Array("ReverseThickness", "ReverseDirection")
2536                     If verdict = "ok" Then Exit For
2537                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2538                     FlipBuiltBaseFlange CStr(member), tried
2539                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2540                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2541                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2542                         FlipBuiltBaseFlange CStr(member), tried
2543                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2546                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2547                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2551     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2552     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2561     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2563     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2564     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2566     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2568     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2570     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2572     Set profileSketch = doc.SketchManager.ActiveSketch
2573     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2575     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2576     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2577     If IsArray(spanStart) Then
2578         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2579         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2580         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2584         doc.ClearSelection2 True
2585         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2587         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2589         segments = profileSketch.GetSketchSegments()
2590         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2591         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2593         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2595         Set endPoint = profileLine.GetEndPoint2()
2596         Require startPoint, "Converted flange edge has no start point"
2597         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2599         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2601         pb = Array(endPoint.X, endPoint.Y, 0#)
2602         count = 4
    End If
2604     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2605     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2606     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2607     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2608     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2609     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2610     For i = 0 To count - 2
2611         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2612         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2614         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2615         EndEntity
2616         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2621     doc.SketchManager.InsertSketch True
2622     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2626     Set flangeEdges(0) = edge
2627     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2628     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2636     ReDim edges(count - 1)
2637     ReDim sketches(count - 1)
2638     For i = 0 To count - 1
2639         Set edges(i) = flangeEdges(i)
2640         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2643     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2644     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2645     edgeList = edges
2646     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2648     result = flangeData.AddEdges(edgeList, sketchList)
2649     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2651     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2653     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2655     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2657     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2659     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2661     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2663     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2665     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2667     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2669     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2670     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2672         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2674         flangeData.UseReliefRatio = (reliefMode = 1)
2675         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2677             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2680             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2682             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2686     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2687     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2689     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2690     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2692     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2693     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2694         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2696     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2702     If reliefType = swCornerCircularRelief Then
2703         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2705         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2707         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2709         kept = cornerItem.SlotLength
    Else
2711         Exit Sub
    End If
2713     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2720     lengthMode = probeCandidate
2721     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2722     MultiEdgeLength = height
2723     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2724     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2725     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2735     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2739     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2740     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2742     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2744     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2745     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2749         RecordMitigation "corner-relief-body-scope", True, True
2750         bodyList = SolidBodies()
2751         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2752         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2754         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2756         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2757         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2758         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2759         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2761         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2762         If reliefError = swCornerReliefError_InvalidBody Then
2763             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2765             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2766             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2768             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2770         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2772     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2773     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2774     For index = LBound(corners) To UBound(corners)
2775         Set cornerItem = corners(index)
2776         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2778             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2780             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2782             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2787     For index = LBound(corners) To UBound(corners)
2788         Set cornerItem = corners(index)
2789         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2792     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2793     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2794     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2804     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2806     b = edge.GetEndVertex().GetPoint()
2807     length = PointDistance(a, b)
2808     If kind = "width" Then
2809         If PointDistance(corner, b) < 0.000000001 Then
2810             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2812             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2814         startAt = firstValue: endAt = firstValue + secondValue
    Else
2816         k = 0
2817         For i = 1 To 2
2818             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2820         If b(k) < a(k) Then
2821             swap = a: a = b: b = swap
        End If
2823         startAt = firstValue: endAt = length - secondValue
    End If
2825     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2826     For i = 0 To 2
2827         unit(i) = (b(i) - a(i)) / length
2828         startPoint(i) = a(i) + unit(i) * startAt
2829         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2831     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2838     first = LBound(matrix)
2839     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2840     length = Sqr(du * du + dv * dv)
2841     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2842     nu = -dv / length: nv = du / length
2843     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2844     If component * side < 0 Then
2845         nu = -nu: nv = -nv: component = -component
    End If
2847     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2848     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2859     candidate = probeCandidate
2860     If Len(candidate) = 0 Then candidate = "reverse-false"
2861     reverseSide = (Right$(candidate, 12) = "reverse-true")
2862     before = MeasuredExtreme(hemAxis, 1)
2863     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2864     target(0) = x: target(1) = y: target(2) = z
2865     If Left$(candidate, 15) = "edge-other-face" Then
2866         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2869     doc.ClearSelection2 True
2870     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2871     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2873     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2874     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2876     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2877     after = MeasuredExtreme(hemAxis, 1)
2878     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2879     added = volumeAfter - volumeBefore
2880     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2881     If added < 0.001 Then
2882         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2883         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2885     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2886     middle = before - thickness * 1000# / 2#
2887     delta = centroid - middle
2888     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2889     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2890     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2891     probeNote = noteText
2892     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2897     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2898     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2899         RecordMitigation "hem-edge-at-flange-top", False, True
2900         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2905     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2915     matrix = view.ModelToViewTransform.ArrayData
2916     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2917     first = LBound(matrix)
2918     For i = 0 To 5
2919         ones = 0
2920         zeros = 0
2921         For j = 0 To 2
2922             If i < 3 Then
2923                 value = CDbl(matrix(first + 3 * i + j))
            Else
2925                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2927             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2928             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2930         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2932     For i = 0 To 2
2933         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2940     first = LBound(matrix)
2941     For j = 0 To 2
2942         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2944     For i = 0 To 2
2945         For j = 0 To 2
2946             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2949     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2953     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2961     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2966     For i = 0 To 2
2967         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2969     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2975     stored = record(key)
2976     If convert = 0 Then
2977         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2979         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2990     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2992     matrix = view.ModelToViewTransform.ArrayData
2993     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2995     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2996     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2997     Set found = New Collection
2998     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
3000         Set curve = entity.GetCurve()
3001         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
3003             If curve.IsLine() Then
3004                 Set record = CreateObject("Scripting.Dictionary")
3005                 record("kind") = "line"
3006                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
3008                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3010                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
3012                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3015                 parameters = curve.CircleParams
3016                 Set record = CreateObject("Scripting.Dictionary")
3017                 record("kind") = "circle"
3018                 Set record("entity") = entity
3019                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3021                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3026     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3027     chosen = -1
3028     For convert = 0 To 1
3029         ok = True
3030         For Each record In found
3031             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3032             If record("kind") = "line" Then
3033                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3036         If ok Then
3037             chosen = convert
3038             Exit For
        End If
    Next convert
3041     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3042     spaceName = IIf(chosen = 0, "model", "view")
3043     For Each record In found
3044         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3045         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3047     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3053     For Each record In records
3054         If record("kind") = "line" Then
3055             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3056                 Set PlanSingle = record
3057                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3066     For Each record In records
3067         If record("kind") = "circle" Then
3068             If NearFlat(record("a"), point) Then
3069                 Set PlanReference = record
3070                 Exit Function
            End If
        End If
    Next record
3074     For Each record In records
3075         If record("kind") = "line" Then
3076             a = record("a")
3077             b = record("b")
3078             runX = b(0) - a(0)
3079             runY = b(1) - a(1)
3080             size = Sqr(runX * runX + runY * runY)
3081             If size > 0.000000001 Then
3082                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3083                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3084                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3085                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3086                         Set PlanReference = record
3087                         Exit Function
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
3099     dx = second(0) - first(0)
3100     dy = second(1) - first(1)
3101     length = Sqr(dx * dx + dy * dy)
3102     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3103     Set lineRecord = PlanSingle(records, first, second)
3104     If Not lineRecord Is Nothing Then
3105         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3107         DimensionPlan.Add lineRecord
3108         Exit Function
    End If
3110     Set one = PlanReference(records, first, dx / length, dy / length)
3111     Set two = PlanReference(records, second, dx / length, dy / length)
3112     If one Is Nothing Or two Is Nothing Then Exit Function
3113     If one Is two Then Exit Function
3114     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3116     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3118     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3122     On Error GoTo Failed
3123     Pick entity, appendSelection, 0
3124     TryPick = True
3125     Exit Function
Failed:
3127     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3134     doc.ClearSelection2 True
3135     If source Is Nothing Then
3136         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3138         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3141         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3143         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3145         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3147     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3149     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3151     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3152         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3154         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3156         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3158         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3159         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3161     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3167     For Each record In plan
3168         If Len(kinds) > 0 Then kinds = kinds & "+"
3169         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3172     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3174     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3176     doc.ClearSelection2 True
3177     Set pickView = view
3178     i = 0
3179     For Each record In plan
3180         If Not TryPick(record("entity"), i > 0) Then
3181             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3183             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3184             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3186         i = i + 1
    Next record
3188     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3190     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3192     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3194     Set display = doc.AddDimension2(textX, textY, 0#)
3195     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3197     Set dimensionValue = display.GetDimension2(0)
3198     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3200     measured = dimensionValue.SystemValue / 0.001
3201     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3203     doc.ClearSelection2 True
3204     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3210     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3212     Set view = drawingInterface.GetFirstView()
3213     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3215         Set display = view.GetFirstDisplayDimension5()
3216         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3218             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3219             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3221             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3223             If seen.Exists(key) Then
3224                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3227                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3230             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3233         Set view = view.GetNextView()
    Loop
3235     For i = LBound(expected) To UBound(expected)
3236         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3238         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3239         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3241             seen.Remove key
        Else
3243             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3247     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3248     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3259     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3261     Set sheetObject = drawingInterface.GetCurrentSheet()
3262     Require sheetObject, "The new drawing has no current sheet"
3263     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3265     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3266     labels = Array("base", "vertical", "beside")
3267     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3268     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3269     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3270     For k = 0 To 2
3271         Set activeView = views(k)
3272         axes(k) = ViewDrop(activeView)
3273         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3275         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3277     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3278     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3279     ReDim expected(UBound(dims))
3280     For index = 0 To UBound(dims)
3281         dimensionItem = dims(index)
3282         expected(index) = CDbl(dimensionItem(0))
3283         chosenView = -1
3284         For k = 0 To 2
3285             If Not cacheDone(k) Then
3286                 Set activeView = views(k)
3287                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3288                 cacheDone(k) = True
            End If
3290             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3291             If Not plan Is Nothing Then
3292                 chosenView = k
3293                 Exit For
            End If
        Next k
3296         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3297         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3299         outline = activeView.GetOutline()
3300         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3301         text = ""
    stepLabel = currentIdentity & ": Count"
3303         For k = 0 To plan.Count - 1
3304             If k > 0 Then text = text & " + "
3305             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3308         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3310     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3317     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3319     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3320     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3322     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3323     If Err.Number = 0 Then SaveFile path
3324     failureNumber = Err.Number
3325     failure = Err.Description
3326     failingStep = stepLabel
3327     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3329     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3330     stepLabel = failingStep
3331     On Error GoTo 0
3332     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3333     stepLabel = currentIdentity & ": DXF file check"
3334     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3336     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3338     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3340     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3345     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3346     Set BreakCornerFeature = NewestFeature()
3347     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3349     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3355     Set FoldedFlatPattern = FindFeature("FlatPattern")
3356     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3358     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3359     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3360     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3372     along = distance: across = distance * Tan(angle)
3373     If wantFlipped Then
3374         wanted = across: other = along
    Else
3376         wanted = along: other = across
    End If
3378     flipBit = wantFlipped
3379     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3381         doc.ClearSelection2 True
3382         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3383         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3385         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3386         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3387         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3389         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3390         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3391         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3392         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3393         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3395         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3397         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3399         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3400         flipBit = Not flipBit
    Next attempt
3402     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3403     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3410     RecordMitigation "fillet3-variable-doc-example", True, True
3411     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3413     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3415         doc.ClearSelection2 True
3416         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3419     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3420     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3431     RecordMitigation "fillet-variable-featuredata", True, True
3432     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3433     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3434     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3436     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3438     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3439     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3441     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3442     Set edgeArray(0) = edge
3443     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3445     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3447     count = filletData.FilletItemsCount
3448     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3450         RecordMitigation "fillet-variable-access-selections", True, True
3451         firstCount = count
3452         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3453         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3455         accessed = filletData.AccessSelections(doc, Nothing)
3456         failureNumber = Err.Number
3457         failure = Err.Description
3458         Err.Clear
3459         On Error GoTo 0
3460         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3464             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3465             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3467         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3469         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3471         count = filletData.FilletItemsCount
3472         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3474             If accessed Then filletData.ReleaseSelectionAccess
3475             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3477         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3480     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3482     Set ends(1) = edge.GetEndVertex()
3483     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3485         Set filletItem = filletData.GetFilletItemAtIndex(index)
3486         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3487         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3489         point = filletItem.GetPoint()
3490         failure = Err.Description
3491         If Err.Number <> 0 Then point = Empty
3492         Err.Clear
3493         On Error GoTo 0
3494         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3495         matched = -1
3496         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3498             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3500         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3501         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3502         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3504         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3507     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3509     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3510     If VariableFilletFeatureData Is Nothing Then
3511         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3513         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3519     IsFilletCandidate = (itemName = "fillet3-help-sized-arrays" Or itemName = "fillet3-edge-plus-control-point" Or itemName = "featurefillet-edge-plus-control-point" Or itemName = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3524     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3525     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3531     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3533     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3534     If Err.Number <> 0 Then
3535         Err.Clear
3536         SelectionDetail = "sel=?"
3537         Exit Function
    End If
3539     For i = 1 To total
3540         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3542         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3551         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3553         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3555     Err.Clear
3556     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3562     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3564     point = vertex.GetPoint()
3565     If Err.Number <> 0 Or Not IsArray(point) Then
3566         Err.Clear
3567         VertexText = "?"
3568         Exit Function
    End If
3570     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3576     ItemKind = "?"
3577     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3579     found = target.GetPoint()
3580     If Err.Number = 0 Then
3581         ItemKind = "V"
3582         Exit Function
    End If
3584     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3586     Set found = target.GetCurve()
3587     If Err.Number = 0 Then ItemKind = "E"
3588     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3594     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3596     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3597     If Err.Number <> 0 Or filletData Is Nothing Then
3598         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3599         Err.Clear
3600         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3603     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3605     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3607     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3609     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3610     Set edgeArray(0) = edge
3611     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3613     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3615     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3617     Set item = filletData.GetFilletItemAtIndex(0)
3618     If item Is Nothing Then
3619         text = text & " item0=none"
    Else
3621         text = text & " item0=" & ItemKind(item)
    End If
3623     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3624     Err.Clear
3625     FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
3630     If Len(steps) > 0 Then steps = steps & " "
3631     If Err.Number <> 0 Then
3632         steps = steps & label & "=ERR"
    Else
3634         steps = steps & label & "=ok"
    End If
3636     Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
3645     On Error Resume Next
3646     Err.Clear
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3648     Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
3649     If Err.Number <> 0 Or varFilletData Is Nothing Then
3650         NoteAdd "def=none " & Left$(Err.Description, 40)
3651         Err.Clear
3652         Exit Function
    End If
3654     count = -9
    stepLabel = currentIdentity & ": FilletEdgeCount"
3656     count = varFilletData.FilletEdgeCount
3657     steps = "ne=" & CStr(count)
3658     Err.Clear
    stepLabel = currentIdentity & ": DefaultRadius"
3660     varFilletData.DefaultRadius = startRadius
3661     FilletStepNote steps, "dr"
    stepLabel = currentIdentity & ": SetRadius"
3663     varFilletData.SetRadius vertex0, startRadius
3664     FilletStepNote steps, "r0"
    stepLabel = currentIdentity & ": SetRadius"
3666     varFilletData.SetRadius vertex1, endRadius
3667     FilletStepNote steps, "r1"
    stepLabel = currentIdentity & ": GetRadius"
3669     radius0 = varFilletData.GetRadius(vertex0) * 1000#
    stepLabel = currentIdentity & ": GetRadius"
3671     radius1 = varFilletData.GetRadius(vertex1) * 1000#
3672     steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
3673     Err.Clear
3674     NoteAdd steps
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3676     Set created = doc.FeatureManager.CreateFeature(varFilletData)
3677     If Err.Number <> 0 Then
3678         NoteAdd "cf=ERR " & Left$(Err.Description, 40)
3679         Err.Clear
3680         Exit Function
    End If
3682     Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
3688     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3690     p0 = vertex0.GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
3692     p1 = vertex1.GetPoint()
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3694     picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
3695     If Err.Number <> 0 Then
3696         FilletControlPoint = "ERR"
    Else
3698         FilletControlPoint = YesNo(picked)
    End If
3700     Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
3710     chosen = probeCandidate
3711     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3712     middle = (startRadius + endRadius) / 2#
3713     options = 1 Or 4 Or 64 Or 128
3714     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3715     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3717     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3719     Set vertices(1) = edge.GetEndVertex()
3720     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3721     beforeName = NewestName()
3722     returnText = "none"
    stepLabel = currentIdentity & ": ClearSelection2"
3724     doc.ClearSelection2 True
3725     Pick edge, False, 1
3726     If chosen = "createfeature-varfillet-data" Then
3727         Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
3729         If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
3730         NoteAdd "before call " & SelectionDetail()
3731         pairZero(0) = 0#: pairZero(1) = 0#
3732         zeroPair = pairZero
3733         oneZero(0) = 0#
3734         zeroOne = oneZero
3735         onePoint(0) = middle
3736         pointRadius = onePoint
3737         Select Case chosen
            Case "fillet3-help-sized-arrays"
    stepLabel = currentIdentity & ": FeatureFillet3"
3740                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet3"
3743                 Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
    stepLabel = currentIdentity & ": FeatureFillet"
3746                 Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
3748                 Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
3751     If Not feature Is Nothing Then returnText = "feature"
3752     NoteAdd "ret=" & returnText
3753     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3755         Set newest = NewestFeature()
3756         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3758             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3760                 NoteAdd "newest=" & newest.Name
3761                 Set feature = newest
            End If
        End If
    End If
3765     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3769     If value Then
3770         YesNo = "True"
    Else
3772         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3781     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3783     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3785     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3786     If selected Or after = before + 1 Then
3787         If Not selected Then
3788             RecordMitigation "feature-select2-false-but-selected", True, True
3789             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3791         Exit Sub
    End If
3793     If Len(byNameType) > 0 Then
3794         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3796         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3798         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3799             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3800             Exit Sub
        End If
    End If
3803     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3809     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3810     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3812         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3814         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3816         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3817         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3818         If grew = 1 Then
3819             If i > 0 Then
3820                 RecordMitigation "start-point-select-type", True, True
3821                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3823             SelectStartPoint = CStr(kinds(i))
3824             Exit Function
        End If
    Next i
3827     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3833     If candidate Is Nothing Then
3834         Set made = NewestFeature()
    Else
3836         Set made = candidate
    End If
3838     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3840     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3842     shown = made.Name
3843     For Each piece In Split(LCase$(wanted), "|")
3844         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3846     If shown = beforeName Or Not found Then
3847         stepLabel = currentIdentity & ": " & apiName
3848         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3850     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3855     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3857     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3861     If returned Then Exit Sub
3862     RecordMitigation "variable-helix-call-returned-false", False, True
3863     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3871     Set helixData = helix.GetDefinition()
3872     If helixData Is Nothing Then
3873         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3874         Exit Sub
    End If
3876     pitchCount = "n/a"
3877     If wantVariable Then
3878         pitchCount = "unreadable"
3879         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3881         pitchCount = CStr(helixData.PitchCount)
3882         If Err.Number <> 0 Then pitchCount = "unreadable"
3883         Err.Clear
3884         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3887     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3889     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3894     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3895     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3897         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3899     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3901         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3903     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3905         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3907     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3908     If wantVariable And IsNumeric(pitchCount) Then
3909         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3911     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3918     doc.ClearSelection2 True
3919     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3920     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3922     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3923     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3924     HelixReadBack made, expected, label, False, 0
3925     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
3934     chosen = probeCandidate
3935     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
3936     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
3938     doc.ClearSelection2 True
3939     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3941         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3943         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
3945         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3947     beforeName = NewestName()
3948     probeNote = ""
3949     NoteAdd chosen & ": Helixdef " & CStr(defined)
3950     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
3951     If Len(returns) > 0 Then returns = returns & " "
3952     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
3953     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
3955         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
3957         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
3959     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3960         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3961         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
3963     NoteAdd returns
3964     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
3965     editing = "?"
3966     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3968     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
3969     Err.Clear
3970     On Error GoTo 0
3971     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3973     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3974     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
3975     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3976     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3977     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
3982     If failed Then
3983         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
3985         HelixReturnText = "-"
    ElseIf CBool(returned) Then
3987         HelixReturnText = "T"
    Else
3989         HelixReturnText = "F"
3990         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
3996     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3998     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
3999     failed = (Err.Number <> 0)
4000     Err.Clear
4001     On Error GoTo 0
4002     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
4007     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
4009     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
4010     failed = (Err.Number <> 0)
4011     Err.Clear
4012     On Error GoTo 0
4013     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
4018     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
4020     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
4021     failed = (Err.Number <> 0)
4022     Err.Clear
4023     On Error GoTo 0
4024     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
4029     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
4031     returned = doc.ForceRebuild3(True)
4032     failed = (Err.Number <> 0)
4033     Err.Clear
4034     On Error GoTo 0
4035     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
4040     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4049     Set reference = curveFeature.GetSpecificFeature2()
4050     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4052     Set firstEdge = reference.GetFirstSegment()
4053     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
4055     Set curveObject = firstEdge.GetCurve()
4056     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4058     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4060     values = curveObject.Evaluate2(startParameter, 1)
4061     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
4062     first = LBound(values)
4063     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
4064     For i = 0 To 2
4065         helixStart(i) = CDbl(values(first + i))
4066         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
4068     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
4069     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
4070     For i = 0 To 2
4071         helixTangent(i) = helixTangent(i) / length
    Next i
4073     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4080     Set reference = curveFeature.GetSpecificFeature2()
4081     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
4083     Set edge = reference.GetFirstSegment()
4084     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
4085     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
4087         count = reference.GetSegmentCount()
4088         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
4090             Set edge = reference.GetNextSegment()
4091             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
4094     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4101     helixEndKnown = False
4102     On Error GoTo Unavailable
4103     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4105     Set curveObject = lastEdge.GetCurve()
4106     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4108     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4110     values = curveObject.Evaluate2(endParameter, 1)
4111     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4112     first = LBound(values)
4113     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4114     For i = 0 To 2
4115         helixEnd(i) = CDbl(values(first + i))
4116         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4118     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4119     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4120     For i = 0 To 2
4121         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4123     helixEndKnown = True
4124     Exit Sub
Unavailable:
4126     helixEndKnown = False
4127     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4134     Set edge = CurveEdge(curveFeature, wantEnd)
4135     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4137         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4140         Set vertex = edge.GetStartVertex()
    End If
4142     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4144     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4146     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4148     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4150     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4152     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4153     If wantEnd Then
4154         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4156         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4164     If PlaneHas("path-by-name") Then
4165         mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
4167         mode = "path-segments"
    End If
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4170     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4171     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4173         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4175         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4176         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4179         Set reference = curveFeature.GetSpecificFeature2()
4180         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4182         count = reference.GetSegmentCount()
4183         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4185         Set edge = reference.GetFirstSegment()
4186         For i = 1 To count
4187             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4189             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4191             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4193             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4195             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4198         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4199         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4201         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
4210     If Not PlaneHas("circular-profile") Then
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4212         If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
4214     SelectSweepPath curveFeature
4215     If PlaneHas("circular-profile") Then
4216         If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
    stepLabel = currentIdentity & ": InsertProtrusionSwept4"
4218         Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
4221         Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
4222         Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
    stepLabel = currentIdentity & ": TwistControlType"
4224         sweepData.TwistControlType = 0
    stepLabel = currentIdentity & ": Merge"
4226         sweepData.Merge = True
    stepLabel = currentIdentity & ": FeatureScope"
4228         sweepData.FeatureScope = True
    stepLabel = currentIdentity & ": AutoSelect"
4230         sweepData.AutoSelect = True
    stepLabel = currentIdentity & ": MergeSmoothFaces"
4232         sweepData.MergeSmoothFaces = True
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
4234         Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4237         Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
4239     If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
4240         DiagEndFaces
4241         NoteProbe
    End If
4243     Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
4249     baseName = itemName
4250     If InStr(itemName, "+") > 0 Then baseName = Left$(itemName, InStr(itemName, "+") - 1)
4251     IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
4256     PlaneBase = ""
4257     If Not IsPlaneCandidate(probeCandidate) Then Exit Function
4258     PlaneBase = probeCandidate
4259     If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
4264     PlaneHas = False
4265     If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
4270     NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
4275     For i = LBound(values) To UBound(values)
4276         If i > LBound(values) Then text = text & ","
4277         text = text & NoteNumber(CDbl(values(i)))
    Next i
4279     NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
4285     first = LBound(matrix)
4286     scaleFactor = CDbl(matrix(first + 12))
4287     shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
4288     shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
4289     shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
4290     For i = 0 To 2
4291         For j = 0 To 2
4292             result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4295     MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
4299     diagLengthKnown = False
4300     diagLength = 0#
4301     diagEdges = 0
4302     diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
4303     profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle centre, the planar face
    ' centres of the sweep (mm), and the Pierce state.
    Dim text As String
4311     If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
4312     If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
4313     If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
4314     If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
4315     If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
4316     If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
4317     text = text & " pierce=" & diagPierceText
4318     DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
4325     diagLengthKnown = False
4326     On Error Resume Next
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4328     Set reference = curveFeature.GetSpecificFeature2()
4329     If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetSegmentCount"
4331     edgeCount = reference.GetSegmentCount()
    stepLabel = currentIdentity & ": GetFirstSegment"
4333     Set edge = reference.GetFirstSegment()
4334     For i = 1 To edgeCount
4335         If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetCurve"
4337         Set curve = edge.GetCurve()
4338         If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetEndParams"
4340         curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": GetLength3"
4342         total = total + curve.GetLength3(lowParameter, highParameter)
4343         If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": GetNextSegment"
4345         If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
4347     diagLength = total * 1000#
4348     diagEdges = edgeCount
4349     diagLengthKnown = True
4350     AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
4352     Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle centre is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
4359     diagCentreText = ""
4360     On Error Resume Next
    stepLabel = currentIdentity & ": GetCenterPoint2"
4362     Set centrePoint = circleSegment.GetCenterPoint2()
4363     If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": X"
4365     sx = centrePoint.X
    stepLabel = currentIdentity & ": Y"
4367     sy = centrePoint.Y
    stepLabel = currentIdentity & ": Z"
4369     sz = centrePoint.Z
4370     If Err.Number <> 0 Then GoTo Finish
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4372     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4373     If Err.Number <> 0 Then GoTo Finish
4374     If Not MatrixUsable(matrix) Then GoTo Finish
4375     model = MatrixInversePoint(matrix, sx, sy, sz)
4376     diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
4377     AppendLog currentFolder, currentIdentity, "circle centre", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
4379     Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the centre of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
4385     diagFacesText = ""
4386     On Error Resume Next
    stepLabel = currentIdentity & ": GetBodies2"
4388     bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
4389     If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
4390     For i = LBound(bodies) To UBound(bodies)
4391         Set body = bodies(i)
    stepLabel = currentIdentity & ": GetFaces"
4393         faces = body.GetFaces()
4394         If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
4395         For j = LBound(faces) To UBound(faces)
4396             Set face = faces(j)
    stepLabel = currentIdentity & ": IsPlane"
4398             If face.GetSurface().IsPlane() Then
    stepLabel = currentIdentity & ": GetBox"
4400                 box = face.GetBox()
4401                 If Err.Number = 0 And IsArray(box) Then
4402                     first = LBound(box)
4403                     count = count + 1
4404                     If count <= 3 Then
4405                         If Len(text) > 0 Then text = text & ";"
4406                         text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
4409                 Err.Clear
            End If
4411             Err.Clear
        Next j
    Next i
4414     diagFacesText = text
4415     AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
4417     Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
4422     If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4429     doc.SketchManager.Insert3DSketch True
4430     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4431     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4433     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4434     EndEntity
4435     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4437     doc.SketchManager.Insert3DSketch True
4438     Set sketchFeature = NewestFeature()
4439     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4441     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4443     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4445     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4447     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4455     DiagReset
4456     CurveStart curveFeature
4457     diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
4458     note = ""
4459     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4460     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4462     CurveEnd curveFeature
4463     If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
4464     DiagCurveLength curveFeature
4465     chosen = PlaneBase()
4466     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4468     doc.ClearSelection2 True
4469     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4470     first = swRefPlaneReferenceConstraint_Perpendicular
4471     second = swRefPlaneReferenceConstraint_Coincident
4472     If chosen = "origin-on-curve" Then
4473         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4474         second = 0
4475         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4477         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4479         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4481         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4483     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4484     NoteProbe
4485     summary = SelectionSummary()
4486     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4488     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4489     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4490     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4495     If helixStartKnown Then
4496         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4498         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
4506     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4508     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4509     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4510     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4511     first = LBound(matrix)
4512     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4513     If dotValue > 1# Then dotValue = 1#
4514     If dotValue < 0.000000000001 Then
4515         angle = 1.5707963267949
    Else
4517         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4519     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4521     originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
4522     diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
4523     NoteProbe
4524     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4527         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4528         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4529         If dotValue > 1# Then dotValue = 1#
4530         If dotValue < 0.000000000001 Then
4531             farAngle = 1.5707963267949
        Else
4533             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4535         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4537         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4538             RecordMitigation "profile-plane-through-curve-end", True, True
4539             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4540             For i = 0 To 2
4541                 helixStart(i) = helixEnd(i)
4542                 helixTangent(i) = helixEndTangent(i)
            Next i
4544             localValues = farValues
4545             angle = farAngle
4546             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4549     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4550     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4556     doc.ClearSelection2 True
4557     sketchPlane = "on_plane"
4558     Require planeFeature, "Profile plane was not built"
4559     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4561     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4563     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4568     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4569     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4570     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4577     If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the centre to another crossing of the plane with the helix.
4579         diagPierceText = "off"
4580         AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the centre stays on the plane origin, the helix start"
4581         Exit Sub
    End If
4583     diagPierceText = "on"
4584     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4586     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4588     Set centrePoint = circleSegment.GetCenterPoint2()
4589     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4591     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4593     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4595     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4597     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4599     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4600     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4602     doc.SketchAddConstraints "sgATPIERCE"
4603     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4604     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4606     doc.ClearSelection2 True
4607     Exit Sub
Skipped:
4609     reason = Err.Description
4610     On Error Resume Next
4611     RecordMitigation "pierce-relation-skipped", True, True
4612     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4613     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4615     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4619     Select Case index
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
4731     Select Case index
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
4843     Select Case index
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
4855     Select Case index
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
4967     checkFailures = ""
4968     checkReport = ""
4969     Select Case index
        Case 0
4971             ExpectVolume 6000.0#
4972             ExpectBound 0, -1, -10.0#
4973             ExpectBound 1, -1, -15.0#
4974             ExpectBound 2, -1, 0.0#
4975             ExpectBound 0, 1, 10.0#
4976             ExpectBound 1, 1, 15.0#
4977             ExpectBound 2, 1, 10.0#
        Case 1
4979             ExpectVolume 7200.0#
4980             ExpectBound 0, -1, -10.0#
4981             ExpectBound 1, -1, -15.0#
4982             ExpectBound 2, -1, 0.0#
4983             ExpectBound 0, 1, 10.0#
4984             ExpectBound 1, 1, 15.0#
4985             ExpectBound 2, 1, 12.0#
        Case 2
4987             ExpectVolume 62831.85#
4988             ExpectBound 0, -1, -30.0#
4989             ExpectBound 1, -1, -30.0#
4990             ExpectBound 2, -1, 0.0#
4991             ExpectBound 0, 1, 30.0#
4992             ExpectBound 1, 1, 30.0#
4993             ExpectBound 2, 1, 40.0#
        Case 3
4995             ExpectVolume 47123.89#
4996             ExpectBound 2, -1, 0.0#
4997             ExpectBound 2, 1, 40.0#
        Case 4
4999             ExpectVolume 5803.65#
5000             ExpectBound 0, -1, -10.0#
5001             ExpectBound 1, -1, -15.0#
5002             ExpectBound 2, -1, 0.0#
5003             ExpectBound 0, 1, 10.0#
5004             ExpectBound 1, 1, 15.0#
5005             ExpectBound 2, 1, 10.0#
        Case 5
5007             ExpectVolume 5671.7#
5008             ExpectBound 0, -1, -10.0#
5009             ExpectBound 1, -1, -15.0#
5010             ExpectBound 2, -1, 0.0#
5011             ExpectBound 0, 1, 10.0#
5012             ExpectBound 1, 1, 15.0#
5013             ExpectBound 2, 1, 10.0#
        Case 6
5015             ExpectVolume 5991.42#
5016             ExpectBound 0, -1, -10.0#
5017             ExpectBound 1, -1, -15.0#
5018             ExpectBound 2, -1, 0.0#
5019             ExpectBound 0, 1, 10.0#
5020             ExpectBound 1, 1, 15.0#
5021             ExpectBound 2, 1, 10.0#
        Case 7
5023             ExpectVolume 5980.69#
5024             ExpectBound 0, -1, -10.0#
5025             ExpectBound 1, -1, -15.0#
5026             ExpectBound 2, -1, 0.0#
5027             ExpectBound 0, 1, 10.0#
5028             ExpectBound 1, 1, 15.0#
5029             ExpectBound 2, 1, 10.0#
        Case 8
5031             ExpectVolume 5982.83#
5032             ExpectBound 0, -1, -10.0#
5033             ExpectBound 1, -1, -15.0#
5034             ExpectBound 2, -1, 0.0#
5035             ExpectBound 0, 1, 10.0#
5036             ExpectBound 1, 1, 15.0#
5037             ExpectBound 2, 1, 10.0#
        Case 9
5039             ExpectBound 0, -1, -10.0#
5040             ExpectBound 1, -1, -15.0#
5041             ExpectBound 2, -1, 0.0#
5042             ExpectBound 0, 1, 10.0#
5043             ExpectBound 1, 1, 15.0#
5044             ExpectBound 2, 1, 10.0#
        Case 10
5046             ExpectBound 0, -1, -10.0#
5047             ExpectBound 1, -1, -15.0#
5048             ExpectBound 2, -1, 0.0#
5049             ExpectBound 0, 1, 10.0#
5050             ExpectBound 1, 1, 15.0#
5051             ExpectBound 2, 1, 10.0#
        Case 11
5053             ExpectVolume 5990.0#
5054             ExpectBound 0, -1, -10.0#
5055             ExpectBound 1, -1, -15.0#
5056             ExpectBound 2, -1, 0.0#
5057             ExpectBound 0, 1, 10.0#
5058             ExpectBound 1, 1, 15.0#
5059             ExpectBound 2, 1, 10.0#
        Case 12
5061             ExpectVolume 5977.5#
5062             ExpectBound 0, -1, -10.0#
5063             ExpectBound 1, -1, -15.0#
5064             ExpectBound 2, -1, 0.0#
5065             ExpectBound 0, 1, 10.0#
5066             ExpectBound 1, 1, 15.0#
5067             ExpectBound 2, 1, 10.0#
        Case 13
5069             ExpectVolume 5980.0#
5070             ExpectBound 0, -1, -10.0#
5071             ExpectBound 1, -1, -15.0#
5072             ExpectBound 2, -1, 0.0#
5073             ExpectBound 0, 1, 10.0#
5074             ExpectBound 1, 1, 15.0#
5075             ExpectBound 2, 1, 10.0#
        Case 14
5077             ExpectVolume 5980.0#
5078             ExpectBound 0, -1, -10.0#
5079             ExpectBound 1, -1, -15.0#
5080             ExpectBound 2, -1, 0.0#
5081             ExpectBound 0, 1, 10.0#
5082             ExpectBound 1, 1, 15.0#
5083             ExpectBound 2, 1, 10.0#
        Case 15
5085             ExpectVolume 5976.91#
5086             ExpectBound 0, -1, -10.0#
5087             ExpectBound 1, -1, -15.0#
5088             ExpectBound 2, -1, 0.0#
5089             ExpectBound 0, 1, 10.0#
5090             ExpectBound 1, 1, 15.0#
5091             ExpectBound 2, 1, 10.0#
        Case 16
5093             ExpectVolume 5976.91#
5094             ExpectBound 0, -1, -10.0#
5095             ExpectBound 1, -1, -15.0#
5096             ExpectBound 2, -1, 0.0#
5097             ExpectBound 0, 1, 10.0#
5098             ExpectBound 1, 1, 15.0#
5099             ExpectBound 2, 1, 10.0#
        Case 17
5101             ExpectVolume 2098.5#
5102             ExpectBound 0, -1, -10.0#
5103             ExpectBound 1, -1, -15.0#
5104             ExpectBound 2, -1, 0.0#
5105             ExpectBound 0, 1, 10.0#
5106             ExpectBound 1, 1, 15.0#
5107             ExpectBound 2, 1, 10.0#
        Case 18
5109             ExpectVolume 2672.0#
5110             ExpectBound 0, -1, -10.0#
5111             ExpectBound 1, -1, -15.0#
5112             ExpectBound 2, -1, 0.0#
5113             ExpectBound 0, 1, 10.0#
5114             ExpectBound 1, 1, 15.0#
5115             ExpectBound 2, 1, 10.0#
        Case 19
5117             ExpectVolume 11623.01#
5118             ExpectBound 0, -1, 0.0#
5119             ExpectBound 1, -1, 0.0#
5120             ExpectBound 2, -1, 0.0#
5121             ExpectBound 0, 1, 60.0#
5122             ExpectBound 1, 1, 40.0#
5123             ExpectBound 2, 1, 5.0#
        Case 20
5125             ExpectVolume 11497.35#
5126             ExpectBound 0, -1, 0.0#
5127             ExpectBound 1, -1, 0.0#
5128             ExpectBound 2, -1, 0.0#
5129             ExpectBound 0, 1, 60.0#
5130             ExpectBound 1, 1, 40.0#
5131             ExpectBound 2, 1, 5.0#
        Case 21
5133             ExpectVolume 13288.94#
5134             ExpectBound 0, -1, -30.0#
5135             ExpectBound 1, -1, -30.0#
5136             ExpectBound 2, -1, 0.0#
5137             ExpectBound 0, 1, 30.0#
5138             ExpectBound 1, 1, 30.0#
5139             ExpectBound 2, 1, 5.0#
        Case 22
5141             ExpectVolume 13006.19#
5142             ExpectBound 0, -1, -30.0#
5143             ExpectBound 1, -1, -30.0#
5144             ExpectBound 2, -1, 0.0#
5145             ExpectBound 0, 1, 30.0#
5146             ExpectBound 1, 1, 30.0#
5147             ExpectBound 2, 1, 5.0#
        Case 23
5149             ExpectVolume 6250.0#
5150             ExpectBound 0, -1, -10.0#
5151             ExpectBound 1, -1, -20.0#
5152             ExpectBound 2, -1, 0.0#
5153             ExpectBound 0, 1, 10.0#
5154             ExpectBound 1, 1, 20.0#
5155             ExpectBound 2, 1, 10.0#
        Case 24
5157             ExpectVolume 6300.0#
5158             ExpectBound 0, -1, -10.0#
5159             ExpectBound 1, -1, -20.0#
5160             ExpectBound 2, -1, 0.0#
5161             ExpectBound 0, 1, 10.0#
5162             ExpectBound 1, 1, 20.0#
5163             ExpectBound 2, 1, 10.0#
        Case 25
5165             ExpectVolume 825.71#
        Case 26
5167             ExpectVolume 1290.17#
        Case 27
5169             ExpectBound 0, -1, -10.0#
5170             ExpectBound 1, -1, -10.0#
5171             ExpectBound 2, -1, 0.0#
5172             ExpectBound 0, 1, 10.0#
5173             ExpectBound 1, 1, 10.0#
5174             ExpectBound 2, 1, 30.0#
        Case 28
5176             ExpectBound 0, -1, -10.0#
5177             ExpectBound 1, -1, -10.0#
5178             ExpectBound 2, -1, 0.0#
5179             ExpectBound 0, 1, 10.0#
5180             ExpectBound 1, 1, 10.0#
5181             ExpectBound 2, 1, 40.0#
        Case 29
5183             ExpectVolume 6000.0#
5184             ExpectSize 0, 20.0#
5185             ExpectSize 1, 30.0#
5186             ExpectSize 2, 10.0#
        Case 30
5188             ExpectVolume 9375.0#
5189             ExpectSize 0, 25.0#
5190             ExpectSize 1, 30.0#
5191             ExpectSize 2, 12.5#
        Case 31
5193             ExpectVolume 392.7#
5194             ExpectBound 0, -1, -5.0#
5195             ExpectBound 1, -1, -5.0#
5196             ExpectBound 2, -1, 15.0#
5197             ExpectBound 0, 1, 5.0#
5198             ExpectBound 1, 1, 5.0#
5199             ExpectBound 2, 1, 20.0#
        Case 32
5201             ExpectVolume 392.7#
5202             ExpectBound 0, -1, -5.0#
5203             ExpectBound 1, -1, -5.0#
5204             ExpectBound 2, -1, 20.0#
5205             ExpectBound 0, 1, 5.0#
5206             ExpectBound 1, 1, 5.0#
5207             ExpectBound 2, 1, 25.0#
        Case 33
5209             ExpectVolume 299.43#
        Case 34
5211             ExpectVolume 318.09#
        Case 35
5213             ExpectVolume 6000.0#
5214             ExpectBound 0, -1, -10.0#
5215             ExpectBound 1, -1, -15.0#
5216             ExpectBound 2, -1, 0.0#
5217             ExpectBound 0, 1, 10.0#
5218             ExpectBound 1, 1, 15.0#
5219             ExpectBound 2, 1, 10.0#
        Case 36
5221             ExpectVolume 6000.0#
5222             ExpectBound 0, -1, -10.0#
5223             ExpectBound 1, -1, -15.0#
5224             ExpectBound 2, -1, 0.0#
5225             ExpectBound 0, 1, 10.0#
5226             ExpectBound 1, 1, 15.0#
5227             ExpectBound 2, 1, 10.0#
        Case 37
5229             ExpectVolume 392.7#
5230             ExpectSize 0, 5.0#
5231             ExpectSize 1, 5.0#
5232             ExpectSize 2, 20.0#
        Case 38
5234             ExpectVolume 12000.0#
5235             ExpectBound 0, -1, 0.0#
5236             ExpectBound 1, -1, 0.0#
5237             ExpectBound 2, -1, 0.0#
5238             ExpectBound 0, 1, 100.0#
5239             ExpectBound 1, 1, 60.0#
5240             ExpectBound 2, 1, 2.0#
5241             ExpectSheet "bend_radius", 1.0#
5242             ExpectSheet "k_factor", 0.44#
5243             ExpectSheet "thickness", 2.0#
        Case 39
5245             ExpectVolume 15000.0#
5246             ExpectBound 0, -1, 0.0#
5247             ExpectBound 1, -1, 0.0#
5248             ExpectBound 2, -1, 0.0#
5249             ExpectBound 0, 1, 100.0#
5250             ExpectBound 1, 1, 60.0#
5251             ExpectBound 2, 1, 2.5#
5252             ExpectSheet "bend_radius", 1.0#
5253             ExpectSheet "k_factor", 0.44#
5254             ExpectSheet "thickness", 2.5#
        Case 40
5256             ExpectVolume 15428.32#
5257             ExpectBound 0, -1, 0.0#
5258             ExpectBound 1, -1, 0.0#
5259             ExpectBound 2, -1, 0.0#
5260             ExpectBound 0, 1, 100.0#
5261             ExpectBound 2, 1, 20.0#
5262             ExpectSheet "bend_radius", 1.0#
5263             ExpectSheet "k_factor", 0.44#
5264             ExpectSheet "thickness", 2.0#
        Case 41
5266             ExpectVolume 16428.32#
5267             ExpectBound 0, -1, 0.0#
5268             ExpectBound 1, -1, 0.0#
5269             ExpectBound 2, -1, 0.0#
5270             ExpectBound 0, 1, 100.0#
5271             ExpectBound 2, 1, 25.0#
5272             ExpectSheet "bend_radius", 1.0#
5273             ExpectSheet "k_factor", 0.44#
5274             ExpectSheet "thickness", 2.0#
        Case 42
5276             ExpectSheet "bend_radius", 1.0#
5277             ExpectSheet "k_factor", 0.44#
5278             ExpectSheet "thickness", 2.0#
        Case 43
5280             ExpectSheet "bend_radius", 1.0#
5281             ExpectSheet "k_factor", 0.44#
5282             ExpectSheet "thickness", 2.0#
        Case 44
5284             ExpectSheet "bend_radius", 1.0#
5285             ExpectSheet "k_factor", 0.44#
5286             ExpectSheet "thickness", 2.0#
        Case 45
5288             ExpectBound 0, -1, 0.0#
5289             ExpectBound 1, -1, 0.0#
5290             ExpectBound 2, -1, 0.0#
5291             ExpectBound 0, 1, 100.0#
5292             ExpectBound 2, 1, 20.0#
5293             ExpectSheet "bend_radius", 1.0#
5294             ExpectSheet "k_factor", 0.44#
5295             ExpectSheet "thickness", 2.0#
        Case 46
5297             ExpectBound 0, -1, 0.0#
5298             ExpectBound 1, -1, 0.0#
5299             ExpectBound 2, -1, 0.0#
5300             ExpectBound 0, 1, 100.0#
5301             ExpectBound 2, 1, 20.0#
5302             ExpectSheet "bend_radius", 1.0#
5303             ExpectSheet "k_factor", 0.44#
5304             ExpectSheet "thickness", 2.0#
        Case 47
5306             ExpectVolume 15428.32#
5307             ExpectBound 0, -1, 0.0#
5308             ExpectBound 1, -1, 0.0#
5309             ExpectBound 2, -1, 0.0#
5310             ExpectBound 0, 1, 100.0#
5311             ExpectBound 2, 1, 20.0#
5312             ExpectSheet "bend_radius", 1.0#
5313             ExpectSheet "k_factor", 0.44#
5314             ExpectSheet "thickness", 2.0#
        Case 49
5316             ExpectBound 0, -1, 0.0#
5317             ExpectBound 1, -1, 0.0#
5318             ExpectBound 2, -1, 0.0#
5319             ExpectBound 2, 1, 20.0#
5320             ExpectSheet "bend_radius", 1.0#
5321             ExpectSheet "k_factor", 0.44#
5322             ExpectSheet "thickness", 2.0#
        Case 50
5324             ExpectBound 0, -1, 0.0#
5325             ExpectBound 1, -1, 0.0#
5326             ExpectBound 2, -1, 0.0#
5327             ExpectBound 2, 1, 20.0#
5328             ExpectSheet "bend_radius", 1.0#
5329             ExpectSheet "k_factor", 0.44#
5330             ExpectSheet "thickness", 2.0#
        Case 51
5332             ExpectBound 0, -1, 0.0#
5333             ExpectBound 1, -1, 0.0#
5334             ExpectBound 2, -1, 0.0#
5335             ExpectBound 2, 1, 20.0#
5336             ExpectSheet "bend_radius", 1.0#
5337             ExpectSheet "k_factor", 0.44#
5338             ExpectSheet "thickness", 2.0#
        Case 52
5340             ExpectBound 0, -1, 0.0#
5341             ExpectBound 1, -1, 0.0#
5342             ExpectBound 2, -1, 0.0#
5343             ExpectBound 2, 1, 20.0#
5344             ExpectSheet "bend_radius", 1.0#
5345             ExpectSheet "k_factor", 0.44#
5346             ExpectSheet "thickness", 2.0#
        Case 53
5348             ExpectBound 0, -1, 0.0#
5349             ExpectBound 1, -1, 0.0#
5350             ExpectBound 2, -1, 0.0#
5351             ExpectBound 2, 1, 20.0#
5352             ExpectSheet "bend_radius", 1.0#
5353             ExpectSheet "k_factor", 0.44#
5354             ExpectSheet "thickness", 2.0#
        Case 54
5356             ExpectBound 0, -1, 0.0#
5357             ExpectBound 1, -1, 0.0#
5358             ExpectBound 2, -1, 0.0#
5359             ExpectBound 2, 1, 20.0#
5360             ExpectSheet "bend_radius", 1.0#
5361             ExpectSheet "k_factor", 0.44#
5362             ExpectSheet "thickness", 2.0#
        Case 55
5364             ExpectVolume 16970.8#
5365             ExpectSheet "bend_radius", 1.0#
5366             ExpectSheet "k_factor", 0.44#
5367             ExpectSheet "thickness", 2.0#
        Case 56
5369             ExpectVolume 17027.88#
5370             ExpectSheet "bend_radius", 1.0#
5371             ExpectSheet "k_factor", 0.44#
5372             ExpectSheet "thickness", 2.0#
        Case 60
5374             ExpectVolume 16970.8#
5375             ExpectSheet "bend_radius", 1.0#
5376             ExpectSheet "k_factor", 0.44#
5377             ExpectSheet "thickness", 2.0#
        Case 61
5379             ExpectSheet "bend_radius", 1.0#
5380             ExpectSheet "k_factor", 0.44#
5381             ExpectSheet "thickness", 2.0#
        Case 62
5383             ExpectBound 0, -1, 0.0#
5384             ExpectBound 1, -1, 0.0#
5385             ExpectBound 2, -1, 0.0#
5386             ExpectBound 2, 1, 20.0#
5387             ExpectSheet "bend_radius", 1.0#
5388             ExpectSheet "k_factor", 0.44#
5389             ExpectSheet "thickness", 2.0#
        Case 63
5391             ExpectVolume 15428.32#
5392             ExpectSheet "bend_radius", 1.0#
5393             ExpectSheet "k_factor", 0.44#
5394             ExpectSheet "thickness", 2.0#
        Case 64
5396             ExpectVolume 15428.32#
5397             ExpectSheet "bend_radius", 1.0#
5398             ExpectSheet "k_factor", 0.44#
5399             ExpectSheet "thickness", 2.0#
        Case 65
5401             ExpectVolume 15428.32#
5402             ExpectSheet "bend_radius", 1.0#
5403             ExpectSheet "k_factor", 0.44#
5404             ExpectSheet "thickness", 2.0#
        Case 66
5406             ExpectVolume 15428.32#
5407             ExpectSheet "bend_radius", 1.0#
5408             ExpectSheet "k_factor", 0.44#
5409             ExpectSheet "thickness", 2.0#
        Case 67
5411             ExpectVolume 11996.14#
5412             ExpectBound 0, -1, 0.0#
5413             ExpectBound 1, -1, 0.0#
5414             ExpectBound 2, -1, 0.0#
5415             ExpectBound 0, 1, 100.0#
5416             ExpectBound 1, 1, 60.0#
5417             ExpectBound 2, 1, 2.0#
5418             ExpectSheet "bend_radius", 1.0#
5419             ExpectSheet "k_factor", 0.44#
5420             ExpectSheet "thickness", 2.0#
        Case 68
5422             ExpectVolume 11989.27#
5423             ExpectBound 0, -1, 0.0#
5424             ExpectBound 1, -1, 0.0#
5425             ExpectBound 2, -1, 0.0#
5426             ExpectBound 0, 1, 100.0#
5427             ExpectBound 1, 1, 60.0#
5428             ExpectBound 2, 1, 2.0#
5429             ExpectSheet "bend_radius", 1.0#
5430             ExpectSheet "k_factor", 0.44#
5431             ExpectSheet "thickness", 2.0#
        Case 69
5433             ExpectVolume 11984.55#
5434             ExpectBound 0, -1, 0.0#
5435             ExpectBound 1, -1, 0.0#
5436             ExpectBound 2, -1, 0.0#
5437             ExpectBound 0, 1, 100.0#
5438             ExpectBound 1, 1, 60.0#
5439             ExpectBound 2, 1, 2.0#
5440             ExpectSheet "bend_radius", 1.0#
5441             ExpectSheet "k_factor", 0.44#
5442             ExpectSheet "thickness", 2.0#
        Case 70
5444             ExpectVolume 11943.45#
5445             ExpectBound 0, -1, 0.0#
5446             ExpectBound 1, -1, 0.0#
5447             ExpectBound 2, -1, 0.0#
5448             ExpectBound 0, 1, 100.0#
5449             ExpectBound 1, 1, 60.0#
5450             ExpectBound 2, 1, 2.0#
5451             ExpectSheet "bend_radius", 1.0#
5452             ExpectSheet "k_factor", 0.44#
5453             ExpectSheet "thickness", 2.0#
        Case 71
5455             ExpectVolume 11830.35#
5456             ExpectBound 0, -1, 0.0#
5457             ExpectBound 1, -1, 0.0#
5458             ExpectBound 2, -1, 0.0#
5459             ExpectBound 0, 1, 100.0#
5460             ExpectBound 1, 1, 60.0#
5461             ExpectBound 2, 1, 2.0#
5462             ExpectSheet "bend_radius", 1.0#
5463             ExpectSheet "k_factor", 0.44#
5464             ExpectSheet "thickness", 2.0#
        Case 72
5466             ExpectVolume 11660.71#
5467             ExpectBound 0, -1, 0.0#
5468             ExpectBound 1, -1, 0.0#
5469             ExpectBound 2, -1, 0.0#
5470             ExpectBound 0, 1, 100.0#
5471             ExpectBound 1, 1, 60.0#
5472             ExpectBound 2, 1, 2.0#
5473             ExpectSheet "bend_radius", 1.0#
5474             ExpectSheet "k_factor", 0.44#
5475             ExpectSheet "thickness", 2.0#
        Case 73
5477             ExpectVolume 11660.71#
5478             ExpectBound 0, -1, 0.0#
5479             ExpectBound 1, -1, 0.0#
5480             ExpectBound 2, -1, 0.0#
5481             ExpectBound 0, 1, 100.0#
5482             ExpectBound 1, 1, 60.0#
5483             ExpectBound 2, 1, 2.0#
5484             ExpectSheet "bend_radius", 1.0#
5485             ExpectSheet "k_factor", 0.44#
5486             ExpectSheet "thickness", 2.0#
        Case 97
5488             ExpectVolume 792.06#
5489             ExpectBound 0, -1, -11.0#
5490             ExpectBound 1, -1, -0.997#
5491             ExpectBound 2, -1, -11.0#
5492             ExpectBound 0, 1, 11.0#
5493             ExpectBound 1, 1, 20.997#
5494             ExpectBound 2, 1, 11.0#
        Case 98
5496             ExpectVolume 792.06#
5497             ExpectBound 0, -1, -11.0#
5498             ExpectBound 1, -1, -20.997#
5499             ExpectBound 2, -1, -11.0#
5500             ExpectBound 0, 1, 11.0#
5501             ExpectBound 1, 1, 0.997#
5502             ExpectBound 2, 1, 11.0#
        Case 99
5504             ExpectVolume 792.06#
5505             ExpectBound 0, -1, -11.0#
5506             ExpectBound 1, -1, -0.997#
5507             ExpectBound 2, -1, -11.0#
5508             ExpectBound 0, 1, 11.0#
5509             ExpectBound 1, 1, 20.997#
5510             ExpectBound 2, 1, 11.0#
        Case 100
5512             ExpectVolume 792.06#
5513             ExpectBound 0, -1, -11.0#
5514             ExpectBound 1, -1, -0.997#
5515             ExpectBound 2, -1, -11.0#
5516             ExpectBound 0, 1, 11.0#
5517             ExpectBound 1, 1, 20.997#
5518             ExpectBound 2, 1, 11.0#
        Case 101
5520             ExpectVolume 792.06#
5521             ExpectBound 0, -1, -11.0#
5522             ExpectBound 1, -1, -0.997#
5523             ExpectBound 2, -1, -11.0#
5524             ExpectBound 0, 1, 11.0#
5525             ExpectBound 1, 1, 20.997#
5526             ExpectBound 2, 1, 11.0#
        Case 102
5528             ExpectVolume 1580.51#
5529             ExpectBound 1, -1, -1.0#
5530             ExpectBound 1, 1, 1.0#
5531             ExpectSize 0, 57.023#
5532             ExpectSize 1, 2.0#
5533             ExpectSize 2, 59.512#
        Case 103
5535             ExpectBound 1, -1, -0.997#
5536             ExpectBound 1, 1, 20.998#
5537             ExpectSize 0, 28.173#
5538             ExpectSize 1, 21.995#
5539             ExpectSize 2, 28.612#
        Case 104
5541             ExpectBound 0, -1, -11.0#
5542             ExpectBound 1, -1, -0.997#
5543             ExpectBound 2, -1, -11.0#
5544             ExpectBound 0, 1, 11.0#
5545             ExpectBound 2, 1, 11.0#
        Case 105
5547             ExpectVolume 9608.63#
5548             ExpectBound 0, -1, 0.0#
5549             ExpectBound 1, -1, 0.0#
5550             ExpectBound 2, -1, 0.0#
5551             ExpectBound 0, 1, 40.0#
5552             ExpectBound 1, 1, 30.0#
5553             ExpectBound 2, 1, 30.0#
    End Select
5555     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5559     Select Case index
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
5586     Select Case index
        Case 9
5588             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5589             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5590             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5591             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 10
5593             If number = 1 Then CandidateName = "fillet3-help-sized-arrays"
5594             If number = 2 Then CandidateName = "fillet3-edge-plus-control-point"
5595             If number = 3 Then CandidateName = "featurefillet-edge-plus-control-point"
5596             If number = 4 Then CandidateName = "createfeature-varfillet-data"
        Case 49
5598             If number = 1 Then CandidateName = "length-less-thickness"
5599             If number = 2 Then CandidateName = "profile-less-thickness"
5600             If number = 3 Then CandidateName = "offset-less-thickness"
5601             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5603             If number = 1 Then CandidateName = "length-less-thickness"
5604             If number = 2 Then CandidateName = "profile-less-thickness"
5605             If number = 3 Then CandidateName = "offset-less-thickness"
5606             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5608             If number = 1 Then CandidateName = "length-less-thickness"
5609             If number = 2 Then CandidateName = "profile-less-thickness"
5610             If number = 3 Then CandidateName = "offset-less-thickness"
5611             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5613             If number = 1 Then CandidateName = "length-less-thickness"
5614             If number = 2 Then CandidateName = "profile-less-thickness"
5615             If number = 3 Then CandidateName = "offset-less-thickness"
5616             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5618             If number = 1 Then CandidateName = "length-less-thickness"
5619             If number = 2 Then CandidateName = "profile-less-thickness"
5620             If number = 3 Then CandidateName = "offset-less-thickness"
5621             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5623             If number = 1 Then CandidateName = "length-less-thickness"
5624             If number = 2 Then CandidateName = "profile-less-thickness"
5625             If number = 3 Then CandidateName = "offset-less-thickness"
5626             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5628             If number = 1 Then CandidateName = "reverse-false"
5629             If number = 2 Then CandidateName = "reverse-true"
5630             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5631             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5633             If number = 1 Then CandidateName = "reverse-false"
5634             If number = 2 Then CandidateName = "reverse-true"
5635             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5636             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5638             If number = 1 Then CandidateName = "reverse-false"
5639             If number = 2 Then CandidateName = "reverse-true"
5640             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5641             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5643             If number = 1 Then CandidateName = "reverse-false"
5644             If number = 2 Then CandidateName = "reverse-true"
5645             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5646             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5648             If number = 1 Then CandidateName = "length-less-thickness"
5649             If number = 2 Then CandidateName = "profile-less-thickness"
5650             If number = 3 Then CandidateName = "offset-less-thickness"
5651             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5653             If number = 1 Then CandidateName = "edge-distance-align1"
5654             If number = 2 Then CandidateName = "edge-distance-align2"
5655             If number = 3 Then CandidateName = "face-distance-align1"
5656             If number = 4 Then CandidateName = "face-distance-align2"
5657             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5659             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5660             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5661             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5662             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5663             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5664             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5665             If number = 7 Then CandidateName = "edge-start-vertex"
5666             If number = 8 Then CandidateName = "curve-start-vertex"
5667             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 98
5669             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5670             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5671             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5672             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5673             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5674             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5675             If number = 7 Then CandidateName = "edge-start-vertex"
5676             If number = 8 Then CandidateName = "curve-start-vertex"
5677             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 99
5679             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5680             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5681             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5682             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5683             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5684             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5685             If number = 7 Then CandidateName = "edge-start-vertex"
5686             If number = 8 Then CandidateName = "curve-start-vertex"
5687             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 100
5689             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5690             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5691             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5692             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5693             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5694             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5695             If number = 7 Then CandidateName = "edge-start-vertex"
5696             If number = 8 Then CandidateName = "curve-start-vertex"
5697             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 101
5699             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5700             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5701             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5702             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5703             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5704             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5705             If number = 7 Then CandidateName = "edge-start-vertex"
5706             If number = 8 Then CandidateName = "curve-start-vertex"
5707             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 102
5709             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5710             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5711             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5712             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5713             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5714             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5715             If number = 7 Then CandidateName = "edge-start-vertex"
5716             If number = 8 Then CandidateName = "curve-start-vertex"
5717             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 103
5719             If number = 1 Then CandidateName = "edge-start-vertex+no-pierce"
5720             If number = 2 Then CandidateName = "edge-end-vertex+no-pierce"
5721             If number = 3 Then CandidateName = "edge-start-vertex+no-pierce+featuredata"
5722             If number = 4 Then CandidateName = "edge-start-vertex+no-pierce+circular-profile"
5723             If number = 5 Then CandidateName = "edge-start-vertex+no-pierce+path-segments"
5724             If number = 6 Then CandidateName = "edge-start-vertex+no-pierce+path-by-name"
5725             If number = 7 Then CandidateName = "edge-start-vertex"
5726             If number = 8 Then CandidateName = "curve-start-vertex"
5727             If number = 9 Then CandidateName = "edge-end-vertex"
        Case 104
5729             If number = 1 Then CandidateName = "segments-only-height-pitch"
5730             If number = 2 Then CandidateName = "first-pitch-before-insert"
5731             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5736     Select Case index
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
5848     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5852     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5858     Select Case index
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
5934             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5935             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5937             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5938             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5940             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5941             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5943             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5944             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5946             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5947             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5949             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5950             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5952             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5953             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5955             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5956             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5958             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5959             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5961             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5962             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5964             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5965             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5967             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5968             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5970             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5971             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5973             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5974             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5976             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5977             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5979             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5980             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5982             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5983             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5985             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5986             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5988             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5989             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5991             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5992             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5994             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5995             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5997             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5998             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
6000             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
6001             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
6012             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
6017     Select Case index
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
6050     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6053     doc.ClearSelection2 True
6054     StartSketch "XY", Nothing, 0.0#
6055     p = LocalPoint(0.0#, 0.0#, 0.0#)
6056     q = p
6057     p(0) = p(0) - 0.01#
6058     p(1) = p(1) - 0.015#
6059     q(0) = q(0) + 0.01#
6060     q(1) = q(1) + 0.015#
6061     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6062     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6064     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6065     EndEntity
6066     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6067     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6068     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6070     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6072     doc.SketchManager.InsertSketch True
6073     Set feature = NewestFeature()
6074     Remember "0", feature
6075     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6078     doc.ClearSelection2 True
6079     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6081     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6083     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6084     Remember "1", feature
End Sub

Private Sub Build1()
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
6117     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6120     doc.ClearSelection2 True
6121     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6123     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6125     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6126     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
6135     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6138     doc.ClearSelection2 True
6139     StartSketch "XZ", Nothing, 0.0#
6140     p = LocalPoint(0.02#, 0.0#, 0.0#)
6141     q = LocalPoint(0.03#, 0.0#, 0.04#)
6142     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6143     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6145     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6146     EndEntity
6147     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6148     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6149     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6151     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6153     doc.SketchManager.InsertSketch True
6154     Set feature = NewestFeature()
6155     Remember "0", feature
6156     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
6157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6159     doc.ClearSelection2 True
6160     Set feature = Ref("last")
6161     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6163     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6165     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6167     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
6169     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6170     Remember "1", feature
End Sub

Private Sub Build3()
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
6200     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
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
6213     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
6214     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6223     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6226     doc.ClearSelection2 True
6227     StartSketch "XY", Nothing, 0.0#
6228     p = LocalPoint(0.0#, 0.0#, 0.0#)
6229     q = p
6230     p(0) = p(0) - 0.01#
6231     p(1) = p(1) - 0.015#
6232     q(0) = q(0) + 0.01#
6233     q(1) = q(1) + 0.015#
6234     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6235     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6237     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6238     EndEntity
6239     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6240     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6241     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6243     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6245     doc.SketchManager.InsertSketch True
6246     Set feature = NewestFeature()
6247     Remember "0", feature
6248     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6251     doc.ClearSelection2 True
6252     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6254     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6256     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6257     Remember "1", feature
6258     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6261     doc.ClearSelection2 True
6262     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6263     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6265     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6266     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6275     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6278     doc.ClearSelection2 True
6279     StartSketch "XY", Nothing, 0.0#
6280     p = LocalPoint(0.0#, 0.0#, 0.0#)
6281     q = p
6282     p(0) = p(0) - 0.01#
6283     p(1) = p(1) - 0.015#
6284     q(0) = q(0) + 0.01#
6285     q(1) = q(1) + 0.015#
6286     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6287     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6289     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6290     EndEntity
6291     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6292     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6293     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6295     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6297     doc.SketchManager.InsertSketch True
6298     Set feature = NewestFeature()
6299     Remember "0", feature
6300     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6303     doc.ClearSelection2 True
6304     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6306     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6308     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6309     Remember "1", feature
6310     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6313     doc.ClearSelection2 True
6314     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
6315     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6317     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
6318     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6326     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6329     doc.ClearSelection2 True
6330     StartSketch "XY", Nothing, 0.0#
6331     p = LocalPoint(0.0#, 0.0#, 0.0#)
6332     q = p
6333     p(0) = p(0) - 0.01#
6334     p(1) = p(1) - 0.015#
6335     q(0) = q(0) + 0.01#
6336     q(1) = q(1) + 0.015#
6337     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6338     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6340     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6341     EndEntity
6342     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6343     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6344     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6348     doc.SketchManager.InsertSketch True
6349     Set feature = NewestFeature()
6350     Remember "0", feature
6351     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6354     doc.ClearSelection2 True
6355     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6357     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6359     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6360     Remember "1", feature
6361     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6364     doc.ClearSelection2 True
6365     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6367     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6368     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6369     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6377     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6380     doc.ClearSelection2 True
6381     StartSketch "XY", Nothing, 0.0#
6382     p = LocalPoint(0.0#, 0.0#, 0.0#)
6383     q = p
6384     p(0) = p(0) - 0.01#
6385     p(1) = p(1) - 0.015#
6386     q(0) = q(0) + 0.01#
6387     q(1) = q(1) + 0.015#
6388     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6389     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6391     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6392     EndEntity
6393     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6394     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6395     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6397     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6399     doc.SketchManager.InsertSketch True
6400     Set feature = NewestFeature()
6401     Remember "0", feature
6402     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6405     doc.ClearSelection2 True
6406     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6408     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6410     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6411     Remember "1", feature
6412     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6415     doc.ClearSelection2 True
6416     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6418     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6419     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6420     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6428     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6431     doc.ClearSelection2 True
6432     StartSketch "XY", Nothing, 0.0#
6433     p = LocalPoint(0.0#, 0.0#, 0.0#)
6434     q = p
6435     p(0) = p(0) - 0.01#
6436     p(1) = p(1) - 0.015#
6437     q(0) = q(0) + 0.01#
6438     q(1) = q(1) + 0.015#
6439     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6440     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6442     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6443     EndEntity
6444     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6445     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6446     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6448     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6450     doc.SketchManager.InsertSketch True
6451     Set feature = NewestFeature()
6452     Remember "0", feature
6453     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6456     doc.ClearSelection2 True
6457     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6459     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6461     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6462     Remember "1", feature
6463     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6466     doc.ClearSelection2 True
6467     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6468     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6470     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6471     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6472     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6482     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6485     doc.ClearSelection2 True
6486     StartSketch "XY", Nothing, 0.0#
6487     p = LocalPoint(0.0#, 0.0#, 0.0#)
6488     q = p
6489     p(0) = p(0) - 0.01#
6490     p(1) = p(1) - 0.015#
6491     q(0) = q(0) + 0.01#
6492     q(1) = q(1) + 0.015#
6493     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6494     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6496     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6497     EndEntity
6498     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6499     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6500     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6502     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6504     doc.SketchManager.InsertSketch True
6505     Set feature = NewestFeature()
6506     Remember "0", feature
6507     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6510     doc.ClearSelection2 True
6511     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6513     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6515     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6516     Remember "1", feature
6517     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6520     doc.ClearSelection2 True
6521     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6522     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6523     If Not IsFilletCandidate(probeCandidate) Then
6524         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6525         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6527         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6528         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6529         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6531         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6533     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6534     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6544     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6545     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6547     doc.ClearSelection2 True
6548     StartSketch "XY", Nothing, 0.0#
6549     p = LocalPoint(0.0#, 0.0#, 0.0#)
6550     q = p
6551     p(0) = p(0) - 0.01#
6552     p(1) = p(1) - 0.015#
6553     q(0) = q(0) + 0.01#
6554     q(1) = q(1) + 0.015#
6555     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6556     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6558     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6559     EndEntity
6560     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6561     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6562     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6564     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6566     doc.SketchManager.InsertSketch True
6567     Set feature = NewestFeature()
6568     Remember "0", feature
6569     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6572     doc.ClearSelection2 True
6573     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6575     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6577     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6578     Remember "1", feature
6579     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6582     doc.ClearSelection2 True
6583     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6584     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6585     If Not IsFilletCandidate(probeCandidate) Then
6586         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6587         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6589         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6590         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6591         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6593         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6595     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6596     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6604     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6607     doc.ClearSelection2 True
6608     StartSketch "XY", Nothing, 0.0#
6609     p = LocalPoint(0.0#, 0.0#, 0.0#)
6610     q = p
6611     p(0) = p(0) - 0.01#
6612     p(1) = p(1) - 0.015#
6613     q(0) = q(0) + 0.01#
6614     q(1) = q(1) + 0.015#
6615     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6616     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6618     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6619     EndEntity
6620     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6621     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6622     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6624     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6626     doc.SketchManager.InsertSketch True
6627     Set feature = NewestFeature()
6628     Remember "0", feature
6629     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6632     doc.ClearSelection2 True
6633     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6635     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6637     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6638     Remember "1", feature
6639     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6642     doc.ClearSelection2 True
6643     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6645     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6646     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6647     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6655     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6658     doc.ClearSelection2 True
6659     StartSketch "XY", Nothing, 0.0#
6660     p = LocalPoint(0.0#, 0.0#, 0.0#)
6661     q = p
6662     p(0) = p(0) - 0.01#
6663     p(1) = p(1) - 0.015#
6664     q(0) = q(0) + 0.01#
6665     q(1) = q(1) + 0.015#
6666     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6667     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6669     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6670     EndEntity
6671     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6672     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6673     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6677     doc.SketchManager.InsertSketch True
6678     Set feature = NewestFeature()
6679     Remember "0", feature
6680     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6683     doc.ClearSelection2 True
6684     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6686     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6688     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6689     Remember "1", feature
6690     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6693     doc.ClearSelection2 True
6694     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6696     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6697     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6698     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6706     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6709     doc.ClearSelection2 True
6710     StartSketch "XY", Nothing, 0.0#
6711     p = LocalPoint(0.0#, 0.0#, 0.0#)
6712     q = p
6713     p(0) = p(0) - 0.01#
6714     p(1) = p(1) - 0.015#
6715     q(0) = q(0) + 0.01#
6716     q(1) = q(1) + 0.015#
6717     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6718     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6720     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6721     EndEntity
6722     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6723     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6724     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6726     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6728     doc.SketchManager.InsertSketch True
6729     Set feature = NewestFeature()
6730     Remember "0", feature
6731     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6734     doc.ClearSelection2 True
6735     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6737     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6739     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6740     Remember "1", feature
6741     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6744     doc.ClearSelection2 True
6745     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6746     If swMajor >= 34 Then
6747         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6749         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6752         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6754     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6755     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6766     doc.ClearSelection2 True
6767     StartSketch "XY", Nothing, 0.0#
6768     p = LocalPoint(0.0#, 0.0#, 0.0#)
6769     q = p
6770     p(0) = p(0) - 0.01#
6771     p(1) = p(1) - 0.015#
6772     q(0) = q(0) + 0.01#
6773     q(1) = q(1) + 0.015#
6774     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6775     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6777     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6778     EndEntity
6779     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6780     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6781     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6783     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6785     doc.SketchManager.InsertSketch True
6786     Set feature = NewestFeature()
6787     Remember "0", feature
6788     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6791     doc.ClearSelection2 True
6792     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6794     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6796     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6797     Remember "1", feature
6798     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6801     doc.ClearSelection2 True
6802     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6803     If swMajor >= 34 Then
6804         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6806         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6809         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6811     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6812     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6820     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6823     doc.ClearSelection2 True
6824     StartSketch "XY", Nothing, 0.0#
6825     p = LocalPoint(0.0#, 0.0#, 0.0#)
6826     q = p
6827     p(0) = p(0) - 0.01#
6828     p(1) = p(1) - 0.015#
6829     q(0) = q(0) + 0.01#
6830     q(1) = q(1) + 0.015#
6831     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6832     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6834     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6835     EndEntity
6836     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6837     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6838     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6840     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6842     doc.SketchManager.InsertSketch True
6843     Set feature = NewestFeature()
6844     Remember "0", feature
6845     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6848     doc.ClearSelection2 True
6849     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6851     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6853     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6854     Remember "1", feature
6855     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6858     doc.ClearSelection2 True
6859     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6860     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6861     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6869     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6872     doc.ClearSelection2 True
6873     StartSketch "XY", Nothing, 0.0#
6874     p = LocalPoint(0.0#, 0.0#, 0.0#)
6875     q = p
6876     p(0) = p(0) - 0.01#
6877     p(1) = p(1) - 0.015#
6878     q(0) = q(0) + 0.01#
6879     q(1) = q(1) + 0.015#
6880     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6881     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6883     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6884     EndEntity
6885     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6886     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6887     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6889     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6891     doc.SketchManager.InsertSketch True
6892     Set feature = NewestFeature()
6893     Remember "0", feature
6894     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6897     doc.ClearSelection2 True
6898     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6900     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6902     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6903     Remember "1", feature
6904     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6907     doc.ClearSelection2 True
6908     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6909     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6910     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6921     doc.ClearSelection2 True
6922     StartSketch "XY", Nothing, 0.0#
6923     p = LocalPoint(0.0#, 0.0#, 0.0#)
6924     q = p
6925     p(0) = p(0) - 0.01#
6926     p(1) = p(1) - 0.015#
6927     q(0) = q(0) + 0.01#
6928     q(1) = q(1) + 0.015#
6929     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6930     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6932     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6933     EndEntity
6934     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6935     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6936     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6938     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6940     doc.SketchManager.InsertSketch True
6941     Set feature = NewestFeature()
6942     Remember "0", feature
6943     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6946     doc.ClearSelection2 True
6947     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6949     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6951     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6952     Remember "1", feature
6953     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6956     doc.ClearSelection2 True
6957     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6959     doc.InsertFeatureShell 0.0015#, False
6960     Set feature = NewestFeature()
6961     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6963     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6964     Remember "2", feature
End Sub

Private Sub Build18()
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
6983     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
7007     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
7008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7010     doc.ClearSelection2 True
7011     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
7013     doc.InsertFeatureShell 0.002#, False
7014     Set feature = NewestFeature()
7015     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
7017     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
7018     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7029     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7032     doc.ClearSelection2 True
7033     StartSketch "XY", Nothing, 0.0#
7034     p = LocalPoint(0.0#, 0.0#, 0.0#)
7035     q = LocalPoint(0.06#, 0.04#, 0.0#)
7036     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7037     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7039     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7040     EndEntity
7041     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7042     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7043     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7045     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7047     doc.SketchManager.InsertSketch True
7048     Set feature = NewestFeature()
7049     Remember "0", feature
7050     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7053     doc.ClearSelection2 True
7054     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7056     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7058     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7059     Remember "1", feature
7060     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7063     doc.ClearSelection2 True
7064     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7065     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7067     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7068     Remember "hole", feature
7069     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7072     doc.ClearSelection2 True
7073     Set axis1 = WorldAxis(1, 0, 0)
7074     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7078     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7080     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7081     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7083     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7085     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7086     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7097     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7100     doc.ClearSelection2 True
7101     StartSketch "XY", Nothing, 0.0#
7102     p = LocalPoint(0.0#, 0.0#, 0.0#)
7103     q = LocalPoint(0.06#, 0.04#, 0.0#)
7104     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7105     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7107     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7108     EndEntity
7109     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7110     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7111     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7113     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7115     doc.SketchManager.InsertSketch True
7116     Set feature = NewestFeature()
7117     Remember "0", feature
7118     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7121     doc.ClearSelection2 True
7122     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7124     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7126     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7127     Remember "1", feature
7128     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7131     doc.ClearSelection2 True
7132     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
7133     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7135     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7136     Remember "hole", feature
7137     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
7138     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7140     doc.ClearSelection2 True
7141     Set axis1 = WorldAxis(1, 0, 0)
7142     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7146     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7148     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7149     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7151     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7153     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
7154     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7163     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
7167     StartSketch "XY", Nothing, 0.0#
7168     p = LocalPoint(0.0#, 0.0#, 0.0#)
7169     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7170     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7172     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7173     EndEntity
7174     Require segment, "Sketch entity creation failed"
7175     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7177     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7179     doc.SketchManager.InsertSketch True
7180     Set feature = NewestFeature()
7181     Remember "0", feature
7182     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7185     doc.ClearSelection2 True
7186     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7188     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7190     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7191     Remember "1", feature
7192     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7195     doc.ClearSelection2 True
7196     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7197     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7199     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7200     Remember "hole", feature
7201     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7204     doc.ClearSelection2 True
7205     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7207     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7209     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7210     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7212     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7214     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
7215     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
7224     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7227     doc.ClearSelection2 True
7228     StartSketch "XY", Nothing, 0.0#
7229     p = LocalPoint(0.0#, 0.0#, 0.0#)
7230     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
7231     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7233     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
7234     EndEntity
7235     Require segment, "Sketch entity creation failed"
7236     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7238     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7240     doc.SketchManager.InsertSketch True
7241     Set feature = NewestFeature()
7242     Remember "0", feature
7243     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7246     doc.ClearSelection2 True
7247     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7249     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7251     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7252     Remember "1", feature
7253     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7256     doc.ClearSelection2 True
7257     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
7258     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7260     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7261     Remember "hole", feature
7262     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
7263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7265     doc.ClearSelection2 True
7266     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
7268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7270     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
7271     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7273     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
7275     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
7276     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7284     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7287     doc.ClearSelection2 True
7288     StartSketch "XY", Nothing, 0.0#
7289     p = LocalPoint(0.0#, 0.0#, 0.0#)
7290     q = p
7291     p(0) = p(0) - 0.01#
7292     p(1) = p(1) - 0.015#
7293     q(0) = q(0) + 0.01#
7294     q(1) = q(1) + 0.015#
7295     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7296     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7298     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7299     EndEntity
7300     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7301     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7302     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7304     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7306     doc.SketchManager.InsertSketch True
7307     Set feature = NewestFeature()
7308     Remember "0", feature
7309     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
7313     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7315     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7317     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7318     Remember "1", feature
7319     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7322     doc.ClearSelection2 True
7323     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7324     p = LocalPoint(0.0#, 0.015#, 0.005#)
7325     q = p
7326     p(0) = p(0) - 0.0025#
7327     p(1) = p(1) - 0.0025#
7328     q(0) = q(0) + 0.0025#
7329     q(1) = q(1) + 0.0025#
7330     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7331     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7333     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7334     EndEntity
7335     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7336     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7337     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7339     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7341     doc.SketchManager.InsertSketch True
7342     Set feature = NewestFeature()
7343     Remember "boss_profile", feature
7344     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
7348     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7350     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7352     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7353     Remember "boss", feature
7354     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7357     doc.ClearSelection2 True
7358     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7360     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7362     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7363     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7365     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7367     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7368     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7376     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7379     doc.ClearSelection2 True
7380     StartSketch "XY", Nothing, 0.0#
7381     p = LocalPoint(0.0#, 0.0#, 0.0#)
7382     q = p
7383     p(0) = p(0) - 0.01#
7384     p(1) = p(1) - 0.015#
7385     q(0) = q(0) + 0.01#
7386     q(1) = q(1) + 0.015#
7387     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7388     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7390     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7391     EndEntity
7392     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7393     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7394     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7398     doc.SketchManager.InsertSketch True
7399     Set feature = NewestFeature()
7400     Remember "0", feature
7401     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7404     doc.ClearSelection2 True
7405     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7407     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7409     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7410     Remember "1", feature
7411     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7414     doc.ClearSelection2 True
7415     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7416     p = LocalPoint(0.0#, 0.015#, 0.005#)
7417     q = p
7418     p(0) = p(0) - 0.003#
7419     p(1) = p(1) - 0.0025#
7420     q(0) = q(0) + 0.003#
7421     q(1) = q(1) + 0.0025#
7422     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7423     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7425     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7426     EndEntity
7427     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7428     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7429     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7431     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7433     doc.SketchManager.InsertSketch True
7434     Set feature = NewestFeature()
7435     Remember "boss_profile", feature
7436     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7439     doc.ClearSelection2 True
7440     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7442     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7444     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7445     Remember "boss", feature
7446     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7449     doc.ClearSelection2 True
7450     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7452     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7454     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7455     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7457     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7459     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7460     Remember "4", feature
End Sub

Private Sub Build25()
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
7512     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7515     doc.ClearSelection2 True
7516     StartSketch "YZ", Nothing, 0.0#
7517     p = LocalPoint(0.0#, 0.0#, 0.0#)
7518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7519     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7521     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7522     EndEntity
7523     Require segment, "Sketch entity creation failed"
7524     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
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

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7552     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
7556     StartSketch "XY", Nothing, 0.0#
7557     p = LocalPoint(0.0#, 0.0#, 0.0#)
7558     q = LocalPoint(0.03#, 0.0#, 0.0#)
7559     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7560     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7562     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7563     EndEntity
7564     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7566     segment.ConstructionGeometry = False
7567     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7568     p = LocalPoint(0.03#, 0.0#, 0.0#)
7569     q = LocalPoint(0.04#, 0.01#, 0.0#)
7570     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7571     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7572     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7574     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7575     EndEntity
7576     Require segment, "Sketch entity creation failed"
7577     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7578     p = LocalPoint(0.04#, 0.01#, 0.0#)
7579     q = LocalPoint(0.04#, 0.03#, 0.0#)
7580     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7581     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7583     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7584     EndEntity
7585     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7587     segment.ConstructionGeometry = False
7588     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7590     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7592     doc.SketchManager.InsertSketch True
7593     Set feature = NewestFeature()
7594     Remember "path", feature
7595     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7598     doc.ClearSelection2 True
7599     StartSketch "YZ", Nothing, 0.0#
7600     p = LocalPoint(0.0#, 0.0#, 0.0#)
7601     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7602     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7604     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7605     EndEntity
7606     Require segment, "Sketch entity creation failed"
7607     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7609     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7611     doc.SketchManager.InsertSketch True
7612     Set feature = NewestFeature()
7613     Remember "profile", feature
7614     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7617     doc.ClearSelection2 True
7618     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7620     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7621     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7623     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7625     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7626     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7635     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7638     doc.ClearSelection2 True
7639     StartSketch "XY", Nothing, 0.0#
7640     p = LocalPoint(0.0#, 0.0#, 0.0#)
7641     q = p
7642     p(0) = p(0) - 0.01#
7643     p(1) = p(1) - 0.01#
7644     q(0) = q(0) + 0.01#
7645     q(1) = q(1) + 0.01#
7646     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7647     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7649     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7650     EndEntity
7651     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7652     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7653     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7657     doc.SketchManager.InsertSketch True
7658     Set feature = NewestFeature()
7659     Remember "bottom", feature
7660     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7663     doc.ClearSelection2 True
7664     StartSketch "XY", Nothing, 0.03#
7665     p = LocalPoint(0.0#, 0.0#, 0.03#)
7666     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7667     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7669     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7670     EndEntity
7671     Require segment, "Sketch entity creation failed"
7672     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7676     doc.SketchManager.InsertSketch True
7677     Set feature = NewestFeature()
7678     Remember "top", feature
7679     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7682     doc.ClearSelection2 True
7683     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7685     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7686     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7688     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7690     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7691     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7700     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7703     doc.ClearSelection2 True
7704     StartSketch "XY", Nothing, 0.0#
7705     p = LocalPoint(0.0#, 0.0#, 0.0#)
7706     q = p
7707     p(0) = p(0) - 0.01#
7708     p(1) = p(1) - 0.01#
7709     q(0) = q(0) + 0.01#
7710     q(1) = q(1) + 0.01#
7711     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7712     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7714     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7715     EndEntity
7716     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7717     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7718     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7720     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7722     doc.SketchManager.InsertSketch True
7723     Set feature = NewestFeature()
7724     Remember "bottom", feature
7725     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7728     doc.ClearSelection2 True
7729     StartSketch "XY", Nothing, 0.04#
7730     p = LocalPoint(0.0#, 0.0#, 0.04#)
7731     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7732     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7734     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7735     EndEntity
7736     Require segment, "Sketch entity creation failed"
7737     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7739     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7741     doc.SketchManager.InsertSketch True
7742     Set feature = NewestFeature()
7743     Remember "top", feature
7744     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7747     doc.ClearSelection2 True
7748     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7750     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7751     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7753     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7755     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7756     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7765     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7768     doc.ClearSelection2 True
7769     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7771     Set feature = doc.FirstFeature()
7772     Remember "0", feature
7773     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7776     doc.ClearSelection2 True
7777     StartSketch "XY", Nothing, 0.0#
7778     p = LocalPoint(0.0#, 0.0#, 0.0#)
7779     q = p
7780     p(0) = p(0) - 0.01#
7781     p(1) = p(1) - 0.015#
7782     q(0) = q(0) + 0.01#
7783     q(1) = q(1) + 0.015#
7784     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7785     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7787     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7788     EndEntity
7789     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7790     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7791     Set widthDimension = lastDimension
7792     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7794     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7796     doc.SketchManager.InsertSketch True
7797     Set feature = NewestFeature()
7798     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7799     Set widthDimension = Nothing
7800     Remember "1", feature
7801     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7804     doc.ClearSelection2 True
7805     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7807     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7809     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7810     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7812     Set display = feature.GetFirstDisplayDimension()
7813     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7815     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7816     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7825     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7828     doc.ClearSelection2 True
7829     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7831     Set feature = doc.FirstFeature()
7832     Remember "0", feature
7833     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7836     doc.ClearSelection2 True
7837     StartSketch "XY", Nothing, 0.0#
7838     p = LocalPoint(0.0#, 0.0#, 0.0#)
7839     q = p
7840     p(0) = p(0) - 0.0125#
7841     p(1) = p(1) - 0.015#
7842     q(0) = q(0) + 0.0125#
7843     q(1) = q(1) + 0.015#
7844     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7845     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7847     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7848     EndEntity
7849     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7850     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7851     Set widthDimension = lastDimension
7852     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7854     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7856     doc.SketchManager.InsertSketch True
7857     Set feature = NewestFeature()
7858     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7859     Set widthDimension = Nothing
7860     Remember "1", feature
7861     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7864     doc.ClearSelection2 True
7865     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7867     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7869     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7870     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7872     Set display = feature.GetFirstDisplayDimension()
7873     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7875     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7876     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7883     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     StartSketch "XY", Nothing, 0.015#
7888     p = LocalPoint(0.0#, 0.0#, 0.015#)
7889     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7890     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7892     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7893     EndEntity
7894     Require segment, "Sketch entity creation failed"
7895     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7897     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7899     doc.SketchManager.InsertSketch True
7900     Set feature = NewestFeature()
7901     Remember "0", feature
7902     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7905     doc.ClearSelection2 True
7906     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7908     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7910     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7911     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7921     doc.ClearSelection2 True
7922     StartSketch "XY", Nothing, 0.02#
7923     p = LocalPoint(0.0#, 0.0#, 0.02#)
7924     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7925     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7927     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7928     EndEntity
7929     Require segment, "Sketch entity creation failed"
7930     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7932     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7934     doc.SketchManager.InsertSketch True
7935     Set feature = NewestFeature()
7936     Remember "0", feature
7937     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7940     doc.ClearSelection2 True
7941     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7943     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7945     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7946     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7954     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7959     doc.SketchManager.Insert3DSketch True
7960     p = Array(0.0#, 0.0#, 0.0#)
7961     q = Array(0.02#, 0.0#, 0.0#)
7962     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7963     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7965     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7966     EndEntity
7967     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7969     segment.ConstructionGeometry = False
7970     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7971     p = Array(0.02#, 0.0#, 0.0#)
7972     q = Array(0.02#, 0.02#, 0.01#)
7973     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7974     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7976     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7977     EndEntity
7978     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7980     segment.ConstructionGeometry = False
7981     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7983     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7985     doc.SketchManager.Insert3DSketch True
7986     Set feature = NewestFeature()
7987     Remember "path", feature
7988     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7991     doc.ClearSelection2 True
7992     StartSketch "YZ", Nothing, 0.0#
7993     p = LocalPoint(0.0#, 0.0#, 0.0#)
7994     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7995     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7997     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7998     EndEntity
7999     Require segment, "Sketch entity creation failed"
8000     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8002     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8004     doc.SketchManager.InsertSketch True
8005     Set feature = NewestFeature()
8006     Remember "profile", feature
8007     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8010     doc.ClearSelection2 True
8011     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8013     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8014     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8016     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8018     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8019     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
8027     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
8028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8030     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8032     doc.SketchManager.Insert3DSketch True
8033     p = Array(0.0#, 0.0#, 0.0#)
8034     q = Array(0.02#, 0.0#, 0.0#)
8035     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8036     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8038     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8039     EndEntity
8040     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8042     segment.ConstructionGeometry = False
8043     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8044     p = Array(0.02#, 0.0#, 0.0#)
8045     q = Array(0.02#, 0.02#, 0.015#)
8046     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8047     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8049     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8050     EndEntity
8051     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8053     segment.ConstructionGeometry = False
8054     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
8058     doc.SketchManager.Insert3DSketch True
8059     Set feature = NewestFeature()
8060     Remember "path", feature
8061     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
8062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8064     doc.ClearSelection2 True
8065     StartSketch "YZ", Nothing, 0.0#
8066     p = LocalPoint(0.0#, 0.0#, 0.0#)
8067     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
8068     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8070     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
8071     EndEntity
8072     Require segment, "Sketch entity creation failed"
8073     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8075     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8077     doc.SketchManager.InsertSketch True
8078     Set feature = NewestFeature()
8079     Remember "profile", feature
8080     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
8081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8083     doc.ClearSelection2 True
8084     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8086     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8087     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8089     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8091     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8092     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8101     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8104     doc.ClearSelection2 True
8105     StartSketch "XY", Nothing, 0.0#
8106     p = LocalPoint(0.0#, 0.0#, 0.0#)
8107     q = p
8108     p(0) = p(0) - 0.01#
8109     p(1) = p(1) - 0.015#
8110     q(0) = q(0) + 0.01#
8111     q(1) = q(1) + 0.015#
8112     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8113     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8115     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8116     EndEntity
8117     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8118     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8119     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8121     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8123     doc.SketchManager.InsertSketch True
8124     Set feature = NewestFeature()
8125     Remember "0", feature
8126     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8129     doc.ClearSelection2 True
8130     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8132     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8134     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8135     Remember "1", feature
8136     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8139     doc.ClearSelection2 True
8140     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8142     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8144     doc.GraphicsRedraw2
8145     Set feature = lastFeature
8146     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
8166     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
8190     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
8191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8193     doc.ClearSelection2 True
8194     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8196     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8198     doc.GraphicsRedraw2
8199     Set feature = lastFeature
8200     Remember "2", feature
8201     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
8202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8204     doc.ClearSelection2 True
8205     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8207     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8209     doc.GraphicsRedraw2
8210     Set feature = lastFeature
8211     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8218     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8221     doc.ClearSelection2 True
8222     StartSketch "XY", Nothing, 0.0#
8223     p = LocalPoint(0.0#, 0.0#, 0.0#)
8224     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
8225     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8227     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
8228     EndEntity
8229     Require segment, "Sketch entity creation failed"
8230     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8234     doc.SketchManager.InsertSketch True
8235     Set feature = NewestFeature()
8236     Remember "0", feature
8237     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8240     doc.ClearSelection2 True
8241     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8243     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8245     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8246     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8254     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8257     doc.ClearSelection2 True
8258     StartSketch "XY", Nothing, 0.0#
8259     p = LocalPoint(0.0#, 0.0#, 0.0#)
8260     q = LocalPoint(0.1#, 0.06#, 0.0#)
8261     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8262     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8264     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8265     EndEntity
8266     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8267     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8268     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8272     doc.SketchManager.InsertSketch True
8273     Set feature = NewestFeature()
8274     Remember "0", feature
8275     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8278     doc.ClearSelection2 True
8279     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8280     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8288     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8291     doc.ClearSelection2 True
8292     StartSketch "XY", Nothing, 0.0#
8293     p = LocalPoint(0.0#, 0.0#, 0.0#)
8294     q = LocalPoint(0.1#, 0.06#, 0.0#)
8295     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8296     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8298     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8299     EndEntity
8300     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8301     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8302     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8304     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8306     doc.SketchManager.InsertSketch True
8307     Set feature = NewestFeature()
8308     Remember "0", feature
8309     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8312     doc.ClearSelection2 True
8313     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
8314     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8323     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8326     doc.ClearSelection2 True
8327     StartSketch "XY", Nothing, 0.0#
8328     p = LocalPoint(0.0#, 0.0#, 0.0#)
8329     q = LocalPoint(0.1#, 0.06#, 0.0#)
8330     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8331     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8333     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8334     EndEntity
8335     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8336     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8337     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8339     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8341     doc.SketchManager.InsertSketch True
8342     Set feature = NewestFeature()
8343     Remember "0", feature
8344     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8347     doc.ClearSelection2 True
8348     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8349     Remember "1", feature
8350     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8353     doc.ClearSelection2 True
8354     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8355     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8356     Remember "2", feature
End Sub

Private Sub Build41()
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
8392     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8395     doc.ClearSelection2 True
8396     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8397     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8398     Remember "2", feature
End Sub

Private Sub Build42()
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
8434     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8437     doc.ClearSelection2 True
8438     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8439     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8440     Remember "2", feature
End Sub

Private Sub Build43()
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
8476     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8479     doc.ClearSelection2 True
8480     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8481     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8482     Remember "2", feature
End Sub

Private Sub Build44()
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
8518     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8521     doc.ClearSelection2 True
8522     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8523     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8524     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8534     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8537     doc.ClearSelection2 True
8538     StartSketch "XY", Nothing, 0.0#
8539     p = LocalPoint(0.0#, 0.0#, 0.0#)
8540     q = LocalPoint(0.1#, 0.06#, 0.0#)
8541     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8542     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8544     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8545     EndEntity
8546     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8547     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8548     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8550     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8552     doc.SketchManager.InsertSketch True
8553     Set feature = NewestFeature()
8554     Remember "0", feature
8555     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8558     doc.ClearSelection2 True
8559     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8560     Remember "1", feature
8561     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8564     doc.ClearSelection2 True
8565     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8566     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8567     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8568     Remember "2", feature
End Sub

Private Sub Build46()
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
8605     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8608     doc.ClearSelection2 True
8609     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8610     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8611     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8612     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8621     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8624     doc.ClearSelection2 True
8625     StartSketch "XY", Nothing, 0.0#
8626     p = LocalPoint(0.0#, 0.0#, 0.0#)
8627     q = LocalPoint(0.1#, 0.06#, 0.0#)
8628     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8629     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8631     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8632     EndEntity
8633     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8634     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8635     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8637     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8639     doc.SketchManager.InsertSketch True
8640     Set feature = NewestFeature()
8641     Remember "0", feature
8642     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8645     doc.ClearSelection2 True
8646     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8647     Remember "1", feature
8648     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8651     doc.ClearSelection2 True
8652     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8653     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8654     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8667     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8670     doc.ClearSelection2 True
8671     StartSketch "XY", Nothing, 0.0#
8672     p = LocalPoint(0.0#, 0.0#, 0.0#)
8673     q = LocalPoint(0.1#, 0.06#, 0.0#)
8674     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8675     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8677     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8678     EndEntity
8679     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8680     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8681     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8683     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8685     doc.SketchManager.InsertSketch True
8686     Set feature = NewestFeature()
8687     Remember "0", feature
8688     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8691     doc.ClearSelection2 True
8692     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8693     Remember "1", feature
8694     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8697     doc.ClearSelection2 True
8698     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8699     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8700     Set flangeEdges(0) = segment
8701     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8702     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8703     Set flangeEdges(1) = segment
8704     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8705     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8706     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8707     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8716     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8719     doc.ClearSelection2 True
8720     StartSketch "XY", Nothing, 0.0#
8721     p = LocalPoint(0.0#, 0.0#, 0.0#)
8722     q = LocalPoint(0.1#, 0.06#, 0.0#)
8723     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8724     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8726     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8727     EndEntity
8728     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8729     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8730     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8732     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8734     doc.SketchManager.InsertSketch True
8735     Set feature = NewestFeature()
8736     Remember "0", feature
8737     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8740     doc.ClearSelection2 True
8741     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8742     Remember "1", feature
8743     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8746     doc.ClearSelection2 True
8747     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8748     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8749     Set flangeEdges(0) = segment
8750     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8751     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8752     Set flangeEdges(1) = segment
8753     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8754     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8755     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8756     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8765     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8768     doc.ClearSelection2 True
8769     StartSketch "XY", Nothing, 0.0#
8770     p = LocalPoint(0.0#, 0.0#, 0.0#)
8771     q = LocalPoint(0.1#, 0.06#, 0.0#)
8772     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8773     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8775     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8776     EndEntity
8777     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8778     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8779     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8781     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8783     doc.SketchManager.InsertSketch True
8784     Set feature = NewestFeature()
8785     Remember "0", feature
8786     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8789     doc.ClearSelection2 True
8790     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8791     Remember "1", feature
8792     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8795     doc.ClearSelection2 True
8796     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8797     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8798     Set flangeEdges(0) = segment
8799     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8800     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8801     Set flangeEdges(1) = segment
8802     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8803     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8804     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8805     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8814     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8817     doc.ClearSelection2 True
8818     StartSketch "XY", Nothing, 0.0#
8819     p = LocalPoint(0.0#, 0.0#, 0.0#)
8820     q = LocalPoint(0.1#, 0.06#, 0.0#)
8821     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8822     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8824     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8825     EndEntity
8826     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8827     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8828     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8832     doc.SketchManager.InsertSketch True
8833     Set feature = NewestFeature()
8834     Remember "0", feature
8835     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8838     doc.ClearSelection2 True
8839     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8840     Remember "1", feature
8841     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8844     doc.ClearSelection2 True
8845     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8846     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8847     Set flangeEdges(0) = segment
8848     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8849     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8850     Set flangeEdges(1) = segment
8851     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8852     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8853     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8854     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8863     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8866     doc.ClearSelection2 True
8867     StartSketch "XY", Nothing, 0.0#
8868     p = LocalPoint(0.0#, 0.0#, 0.0#)
8869     q = LocalPoint(0.1#, 0.06#, 0.0#)
8870     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8871     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8873     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8874     EndEntity
8875     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8876     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8877     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8881     doc.SketchManager.InsertSketch True
8882     Set feature = NewestFeature()
8883     Remember "0", feature
8884     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8887     doc.ClearSelection2 True
8888     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8889     Remember "1", feature
8890     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8893     doc.ClearSelection2 True
8894     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8895     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8896     Set flangeEdges(0) = segment
8897     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8898     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8899     Set flangeEdges(1) = segment
8900     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8901     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8902     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8903     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8912     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8915     doc.ClearSelection2 True
8916     StartSketch "XY", Nothing, 0.0#
8917     p = LocalPoint(0.0#, 0.0#, 0.0#)
8918     q = LocalPoint(0.1#, 0.06#, 0.0#)
8919     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8920     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8922     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8923     EndEntity
8924     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8925     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8926     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8928     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8930     doc.SketchManager.InsertSketch True
8931     Set feature = NewestFeature()
8932     Remember "0", feature
8933     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8936     doc.ClearSelection2 True
8937     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8938     Remember "1", feature
8939     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8942     doc.ClearSelection2 True
8943     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8944     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8945     Set flangeEdges(0) = segment
8946     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8947     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8948     Set flangeEdges(1) = segment
8949     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8950     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8951     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8952     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8961     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8964     doc.ClearSelection2 True
8965     StartSketch "XY", Nothing, 0.0#
8966     p = LocalPoint(0.0#, 0.0#, 0.0#)
8967     q = LocalPoint(0.1#, 0.06#, 0.0#)
8968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8969     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8971     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8972     EndEntity
8973     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8974     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8975     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8977     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8979     doc.SketchManager.InsertSketch True
8980     Set feature = NewestFeature()
8981     Remember "0", feature
8982     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8985     doc.ClearSelection2 True
8986     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8987     Remember "1", feature
8988     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8991     doc.ClearSelection2 True
8992     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8993     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8994     Remember "2", feature
8995     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8998     doc.ClearSelection2 True
8999     p = Array(0.05#, 0.06#, 0.022#)
9000     p(2) = FlangeTop(p(2), 2, 1)
9001     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
9002     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9011     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9014     doc.ClearSelection2 True
9015     StartSketch "XY", Nothing, 0.0#
9016     p = LocalPoint(0.0#, 0.0#, 0.0#)
9017     q = LocalPoint(0.1#, 0.06#, 0.0#)
9018     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9019     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9021     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9022     EndEntity
9023     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9024     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9025     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9027     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9029     doc.SketchManager.InsertSketch True
9030     Set feature = NewestFeature()
9031     Remember "0", feature
9032     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9037     Remember "1", feature
9038     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9039     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9041     doc.ClearSelection2 True
9042     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9043     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9044     Remember "2", feature
9045     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9048     doc.ClearSelection2 True
9049     p = Array(0.05#, 0.06#, 0.022#)
9050     p(2) = FlangeTop(p(2), 2, 1)
9051     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
9052     Remember "3", feature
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
9073     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9076     doc.ClearSelection2 True
9077     StartSketch "XY", Nothing, 0.0#
9078     p = LocalPoint(0.0#, 0.0#, 0.0#)
9079     q = LocalPoint(0.1#, 0.06#, 0.0#)
9080     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9081     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9083     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9084     EndEntity
9085     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9086     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9087     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9089     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9091     doc.SketchManager.InsertSketch True
9092     Set feature = NewestFeature()
9093     Remember "0", feature
9094     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9097     doc.ClearSelection2 True
9098     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9099     Remember "1", feature
9100     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9103     doc.ClearSelection2 True
9104     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9105     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9106     Remember "2", feature
9107     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9110     doc.ClearSelection2 True
9111     p = Array(0.05#, 0.06#, 0.022#)
9112     p(2) = FlangeTop(p(2), 2, 1)
9113     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
9114     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9123     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9126     doc.ClearSelection2 True
9127     StartSketch "XY", Nothing, 0.0#
9128     p = LocalPoint(0.0#, 0.0#, 0.0#)
9129     q = LocalPoint(0.1#, 0.06#, 0.0#)
9130     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9131     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9133     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9134     EndEntity
9135     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9136     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9137     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9139     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9141     doc.SketchManager.InsertSketch True
9142     Set feature = NewestFeature()
9143     Remember "0", feature
9144     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9147     doc.ClearSelection2 True
9148     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9149     Remember "1", feature
9150     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9153     doc.ClearSelection2 True
9154     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9155     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
9156     Remember "2", feature
9157     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9160     doc.ClearSelection2 True
9161     p = Array(0.05#, 0.06#, 0.022#)
9162     p(2) = FlangeTop(p(2), 2, 1)
9163     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
9164     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9173     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9176     doc.ClearSelection2 True
9177     StartSketch "XY", Nothing, 0.0#
9178     p = LocalPoint(0.0#, 0.0#, 0.0#)
9179     q = LocalPoint(0.1#, 0.06#, 0.0#)
9180     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9181     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9183     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9184     EndEntity
9185     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9186     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9187     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9189     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9191     doc.SketchManager.InsertSketch True
9192     Set feature = NewestFeature()
9193     Remember "0", feature
9194     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9197     doc.ClearSelection2 True
9198     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9199     Remember "1", feature
9200     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9203     doc.ClearSelection2 True
9204     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
9205     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9206     Set flangeEdges(0) = segment
9207     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9208     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
9209     Set flangeEdges(1) = segment
9210     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
9211     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
9212     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
9213     Remember "2", feature
9214     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9217     doc.ClearSelection2 True
9218     Set feature = FoldedFlatPattern()
9219     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9228     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9231     doc.ClearSelection2 True
9232     StartSketch "XY", Nothing, 0.0#
9233     p = LocalPoint(0.0#, 0.0#, 0.0#)
9234     q = LocalPoint(0.1#, 0.06#, 0.0#)
9235     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9236     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9238     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9239     EndEntity
9240     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9241     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9242     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9244     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9246     doc.SketchManager.InsertSketch True
9247     Set feature = NewestFeature()
9248     Remember "0", feature
9249     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9252     doc.ClearSelection2 True
9253     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9254     Remember "1", feature
9255     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9258     doc.ClearSelection2 True
9259     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9260     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
9261     Remember "2", feature
End Sub

Private Sub Build64()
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
9297     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9300     doc.ClearSelection2 True
9301     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9302     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9303     Remember "2", feature
End Sub

Private Sub Build65()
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
9339     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
9343     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9344     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
9345     Remember "2", feature
End Sub

Private Sub Build66()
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
9381     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9384     doc.ClearSelection2 True
9385     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9386     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9387     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9395     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9398     doc.ClearSelection2 True
9399     StartSketch "XY", Nothing, 0.0#
9400     p = LocalPoint(0.0#, 0.0#, 0.0#)
9401     q = LocalPoint(0.1#, 0.06#, 0.0#)
9402     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9422     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9425     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9427     doc.ClearSelection2 True
9428     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9429     Set feature = BreakCornerFeature(0.003#)
9430     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9438     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9441     doc.ClearSelection2 True
9442     StartSketch "XY", Nothing, 0.0#
9443     p = LocalPoint(0.0#, 0.0#, 0.0#)
9444     q = LocalPoint(0.1#, 0.06#, 0.0#)
9445     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9446     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9448     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9449     EndEntity
9450     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9451     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9452     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9456     doc.SketchManager.InsertSketch True
9457     Set feature = NewestFeature()
9458     Remember "0", feature
9459     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9462     doc.ClearSelection2 True
9463     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9464     Remember "1", feature
9465     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9468     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9470     doc.ClearSelection2 True
9471     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9472     Set feature = BreakCornerFeature(0.005#)
9473     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9481     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9482     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9484     doc.ClearSelection2 True
9485     StartSketch "XY", Nothing, 0.0#
9486     p = LocalPoint(0.0#, 0.0#, 0.0#)
9487     q = LocalPoint(0.1#, 0.06#, 0.0#)
9488     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9489     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9491     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9492     EndEntity
9493     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9494     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9495     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9497     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9499     doc.SketchManager.InsertSketch True
9500     Set feature = NewestFeature()
9501     Remember "0", feature
9502     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9503     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9505     doc.ClearSelection2 True
9506     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9507     Remember "1", feature
9508     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9511     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9513     doc.ClearSelection2 True
9514     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9515     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9516     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9517     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9518     Set feature = BreakCornerFeature(0.003#)
9519     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9528     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9531     doc.ClearSelection2 True
9532     StartSketch "XY", Nothing, 0.0#
9533     p = LocalPoint(0.0#, 0.0#, 0.0#)
9534     q = LocalPoint(0.1#, 0.06#, 0.0#)
9535     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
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
9555     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9558     doc.ClearSelection2 True
9559     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9560     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9562     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9563     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9574     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9575     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9577     doc.ClearSelection2 True
9578     StartSketch "XY", Nothing, 0.0#
9579     p = LocalPoint(0.0#, 0.0#, 0.0#)
9580     q = LocalPoint(0.1#, 0.06#, 0.0#)
9581     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9582     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9584     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9585     EndEntity
9586     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9587     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9588     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9590     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9592     doc.SketchManager.InsertSketch True
9593     Set feature = NewestFeature()
9594     Remember "0", feature
9595     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
9599     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9600     Remember "1", feature
9601     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9604     doc.ClearSelection2 True
9605     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9606     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9608     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9609     Remember "hole", feature
9610     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9613     doc.ClearSelection2 True
9614     Set axis1 = WorldAxis(1, 0, 0)
9615     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9617     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9619     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9621     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9622     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9624     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9626     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9627     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9638     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9641     doc.ClearSelection2 True
9642     StartSketch "XY", Nothing, 0.0#
9643     p = LocalPoint(0.0#, 0.0#, 0.0#)
9644     q = LocalPoint(0.1#, 0.06#, 0.0#)
9645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9649     EndEntity
9650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9656     doc.SketchManager.InsertSketch True
9657     Set feature = NewestFeature()
9658     Remember "0", feature
9659     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9662     doc.ClearSelection2 True
9663     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9664     Remember "1", feature
9665     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9668     doc.ClearSelection2 True
9669     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9670     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9672     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9673     Remember "hole", feature
9674     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9677     doc.ClearSelection2 True
9678     Set axis1 = WorldAxis(1, 0, 0)
9679     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9681     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9683     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9685     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9686     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9688     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9690     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9691     Remember "pattern", feature
9692     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9695     doc.ClearSelection2 True
9696     Set feature = ReferencePlane("YZ", 0.05#)
9697     Remember "4", feature
9698     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9701     doc.ClearSelection2 True
9702     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9704     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9706     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9707     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9709     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9710     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9712     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9714     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9715     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9726     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9729     doc.ClearSelection2 True
9730     StartSketch "XY", Nothing, 0.0#
9731     p = LocalPoint(0.0#, 0.0#, 0.0#)
9732     q = LocalPoint(0.1#, 0.06#, 0.0#)
9733     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9734     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9736     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9737     EndEntity
9738     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9739     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9740     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9742     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9744     doc.SketchManager.InsertSketch True
9745     Set feature = NewestFeature()
9746     Remember "0", feature
9747     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9750     doc.ClearSelection2 True
9751     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9752     Remember "1", feature
9753     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9756     doc.ClearSelection2 True
9757     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9758     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9760     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9761     Remember "hole", feature
9762     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9765     doc.ClearSelection2 True
9766     Set axis1 = WorldAxis(1, 0, 0)
9767     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9769     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9771     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9773     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9774     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9776     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9778     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9779     Remember "pattern", feature
9780     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9783     doc.ClearSelection2 True
9784     Set feature = ReferencePlane("YZ", 0.05#)
9785     Remember "4", feature
9786     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9789     doc.ClearSelection2 True
9790     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9792     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9794     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9795     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9797     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9798     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9800     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9802     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9803     Remember "5", feature
9804     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     Set feature = FoldedFlatPattern()
9809     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9815     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9818     doc.ClearSelection2 True
9819     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9820     Set feature = InsertComponent("P01a", "block", transform, True)
9821     Remember "0", feature
9822     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9825     doc.ClearSelection2 True
9826     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9827     Set feature = InsertComponent("P02a", "ring", transform, False)
9828     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9834     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9837     doc.ClearSelection2 True
9838     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9839     Set feature = InsertComponent("P01a", "block", transform, True)
9840     Remember "0", feature
9841     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9844     doc.ClearSelection2 True
9845     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9846     Set feature = InsertComponent("P02a", "ring", transform, False)
9847     Remember "1", feature
9848     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9851     doc.ClearSelection2 True
9852     Set feature = components("block")
9853     Ground feature, False
9854     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9860     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9863     doc.ClearSelection2 True
9864     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9865     Set feature = InsertComponent("P01a", "block", transform, True)
9866     Remember "0", feature
9867     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9870     doc.ClearSelection2 True
9871     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9872     Set feature = InsertComponent("P02a", "ring", transform, False)
9873     Remember "1", feature
9874     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9875     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9877     doc.ClearSelection2 True
9878     Set feature = components("ring")
9879     Ground feature, True
9880     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9886     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9889     doc.ClearSelection2 True
9890     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9891     Set feature = InsertComponent("P01a", "block", transform, True)
9892     Remember "0", feature
9893     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9896     doc.ClearSelection2 True
9897     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9898     Set feature = InsertComponent("P02a", "ring", transform, False)
9899     Remember "1", feature
9900     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9903     doc.ClearSelection2 True
9904     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9906     feature.Visible = 0
9907     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9913     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9916     doc.ClearSelection2 True
9917     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9918     Set feature = InsertComponent("P01a", "block", transform, True)
9919     Remember "0", feature
9920     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9923     doc.ClearSelection2 True
9924     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9925     Set feature = InsertComponent("P02a", "ring", transform, False)
9926     Remember "1", feature
9927     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9930     doc.ClearSelection2 True
9931     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9933     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9934     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9940     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9943     doc.ClearSelection2 True
9944     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9945     Set feature = InsertComponent("P01a", "block", transform, True)
9946     Remember "0", feature
9947     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9950     doc.ClearSelection2 True
9951     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9952     Set feature = InsertComponent("P02a", "ring", transform, False)
9953     Remember "1", feature
9954     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9957     doc.ClearSelection2 True
9958     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9960     doc.ClearSelection2 True
9961     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9962     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9963     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9964     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9970     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9973     doc.ClearSelection2 True
9974     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9975     Set feature = InsertComponent("P01a", "block", transform, True)
9976     Remember "0", feature
9977     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9980     doc.ClearSelection2 True
9981     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9982     Set feature = InsertComponent("P02a", "ring", transform, False)
9983     Remember "1", feature
9984     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9987     doc.ClearSelection2 True
9988     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9990     doc.ClearSelection2 True
9991     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9992     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9993     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9994     Remember "2", feature
End Sub

Private Sub Build81()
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
10014     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10017     doc.ClearSelection2 True
10018     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10020     doc.ClearSelection2 True
10021     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10022     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10023     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10024     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
10030     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10033     doc.ClearSelection2 True
10034     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10035     Set feature = InsertComponent("P01a", "block", transform, True)
10036     Remember "0", feature
10037     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10040     doc.ClearSelection2 True
10041     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10042     Set feature = InsertComponent("P02a", "ring", transform, False)
10043     Remember "1", feature
10044     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10047     doc.ClearSelection2 True
10048     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10050     doc.ClearSelection2 True
10051     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
10052     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
10053     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10054     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
10060     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10063     doc.ClearSelection2 True
10064     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10065     Set feature = InsertComponent("P01a", "block", transform, True)
10066     Remember "0", feature
10067     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10070     doc.ClearSelection2 True
10071     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10072     Set feature = InsertComponent("P02a", "ring", transform, False)
10073     Remember "1", feature
10074     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10077     doc.ClearSelection2 True
10078     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10080     doc.ClearSelection2 True
10081     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10082     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10083     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
10084     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
10090     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10093     doc.ClearSelection2 True
10094     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10095     Set feature = InsertComponent("P01a", "block", transform, True)
10096     Remember "0", feature
10097     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10100     doc.ClearSelection2 True
10101     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10102     Set feature = InsertComponent("P02a", "ring", transform, False)
10103     Remember "1", feature
10104     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10107     doc.ClearSelection2 True
10108     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10110     doc.ClearSelection2 True
10111     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
10112     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
10113     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
10114     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
10120     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10123     doc.ClearSelection2 True
10124     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10125     Set feature = InsertComponent("P03a", "P03a", transform, True)
10126     Remember "0", feature
10127     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10130     doc.ClearSelection2 True
10131     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10132     Set feature = InsertComponent("P16a", "P16a", transform, False)
10133     Remember "1", feature
10134     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10137     doc.ClearSelection2 True
10138     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10140     doc.ClearSelection2 True
10141     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10142     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10143     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10144     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10146     doc.ClearSelection2 True
10147     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10148     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10149     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10150     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
10156     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10159     doc.ClearSelection2 True
10160     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10161     Set feature = InsertComponent("P03a", "P03a", transform, True)
10162     Remember "0", feature
10163     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10166     doc.ClearSelection2 True
10167     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10168     Set feature = InsertComponent("P16a", "P16a", transform, False)
10169     Remember "1", feature
10170     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10173     doc.ClearSelection2 True
10174     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10176     doc.ClearSelection2 True
10177     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10178     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10179     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10180     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
10182     doc.ClearSelection2 True
10183     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
10184     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
10185     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
10186     Remember "2", feature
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
10198     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10201     doc.ClearSelection2 True
10202     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10203     Set feature = InsertComponent("P01a", "P01a", transform, True)
10204     Remember "0", feature
10205     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10208     doc.ClearSelection2 True
10209     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10210     Set feature = InsertComponent("P16a", "P16a", transform, False)
10211     Remember "1", feature
10212     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10215     doc.ClearSelection2 True
10216     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10217     tangentTry = 0
10218     tangentAlign = 1
10219     tangentLog = ""
10220     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10222         doc.ClearSelection2 True
10223         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10224         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10225         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10226         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
10227         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10228         If tangentOk Then Exit Do
10229         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
10230         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10232         doc.EditUndo2 1
10233         tangentAlign = 1 - tangentAlign
10234         tangentTry = tangentTry + 1
    Loop
10236     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10237     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10238     Remember "2", feature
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
10250     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10253     doc.ClearSelection2 True
10254     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10255     Set feature = InsertComponent("P01a", "P01a", transform, True)
10256     Remember "0", feature
10257     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10260     doc.ClearSelection2 True
10261     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10262     Set feature = InsertComponent("P16a", "P16a", transform, False)
10263     Remember "1", feature
10264     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10267     doc.ClearSelection2 True
10268     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
10269     tangentTry = 0
10270     tangentAlign = 0
10271     tangentLog = ""
10272     Do
    stepLabel = currentIdentity & ": ClearSelection2"
10274         doc.ClearSelection2 True
10275         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
10276         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
10277         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
10278         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
10279         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
10280         If tangentOk Then Exit Do
10281         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
10282         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
10284         doc.EditUndo2 1
10285         tangentAlign = 1 - tangentAlign
10286         tangentTry = tangentTry + 1
    Loop
10288     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
10289     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
10290     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
10299     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10302     doc.ClearSelection2 True
10303     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10304     Set feature = InsertComponent("P01a", "block", transform, True)
10305     Remember "0", feature
10306     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10309     doc.ClearSelection2 True
10310     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10311     Set feature = InsertComponent("P02a", "ring", transform, False)
10312     Remember "1", feature
10313     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10316     doc.ClearSelection2 True
10317     Set axis1 = WorldAxis(1, 0, 0)
10318     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10320     doc.ClearSelection2 True
10321     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10323     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10325     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10327     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10329     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10331     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10333     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10334     Remember "2", feature
End Sub

Private Sub Build90()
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
10357     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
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
10377     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10378     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10384     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10387     doc.ClearSelection2 True
10388     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10389     Set feature = InsertComponent("P01a", "block", transform, True)
10390     Remember "0", feature
10391     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10394     doc.ClearSelection2 True
10395     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10396     Set feature = InsertComponent("P02a", "ring", transform, False)
10397     Remember "1", feature
10398     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10401     doc.ClearSelection2 True
10402     AddConfigurationState "second", Array("ring"), "master"
10403     Set feature = lastFeature
10404     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
10410     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10413     doc.ClearSelection2 True
10414     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10415     Set feature = InsertComponent("P01a", "block", transform, True)
10416     Remember "0", feature
10417     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10420     doc.ClearSelection2 True
10421     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10422     Set feature = InsertComponent("P02a", "ring", transform, False)
10423     Remember "1", feature
10424     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10427     doc.ClearSelection2 True
10428     AddConfigurationState "second", Array("ring"), "second"
10429     Set feature = lastFeature
10430     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10436     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10439     doc.ClearSelection2 True
10440     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10441     Set feature = InsertComponent("P01a", "block", transform, True)
10442     Remember "0", feature
10443     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10446     doc.ClearSelection2 True
10447     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10448     Set feature = InsertComponent("P02a", "ring", transform, False)
10449     Remember "1", feature
10450     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10453     doc.ClearSelection2 True
10454     AddDisplayStateState "View1", Array("ring"), "Default"
10455     Set feature = lastFeature
10456     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10462     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10465     doc.ClearSelection2 True
10466     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10467     Set feature = InsertComponent("P01a", "block", transform, True)
10468     Remember "0", feature
10469     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10472     doc.ClearSelection2 True
10473     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10474     Set feature = InsertComponent("P02a", "ring", transform, False)
10475     Remember "1", feature
10476     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10479     doc.ClearSelection2 True
10480     AddDisplayStateState "View1", Array("ring"), "View1"
10481     Set feature = lastFeature
10482     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10489     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10492     doc.ClearSelection2 True
10493     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10494     Set feature = InsertComponent("P01a", "block", transform, True)
10495     Remember "0", feature
10496     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10499     doc.ClearSelection2 True
10500     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10501     Set feature = InsertComponent("P02a", "ring", transform, False)
10502     Remember "1", feature
10503     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10506     doc.ClearSelection2 True
10507     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10509     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10511     doc.GraphicsRedraw2
10512     Set feature = lastFeature
10513     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10520     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10523     doc.ClearSelection2 True
10524     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10525     Set feature = InsertComponent("P01a", "block", transform, True)
10526     Remember "0", feature
10527     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10530     doc.ClearSelection2 True
10531     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10532     Set feature = InsertComponent("P02a", "ring", transform, False)
10533     Remember "1", feature
10534     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10537     doc.ClearSelection2 True
10538     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10540     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10542     doc.GraphicsRedraw2
10543     Set feature = lastFeature
10544     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10551     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10554     doc.ClearSelection2 True
10555     StartSketch "XZ", Nothing, 0.0#
10556     p = LocalPoint(0.0#, 0.0#, 0.0#)
10557     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10558     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10560     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10561     EndEntity
10562     Require segment, "Sketch entity creation failed"
10563     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10567     doc.SketchManager.InsertSketch True
10568     Set feature = NewestFeature()
10569     Remember "axis_circle", feature
10570     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10573     doc.ClearSelection2 True
10574     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10575     Remember "curve", feature
10576     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10579     doc.ClearSelection2 True
10580     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10581     Remember "profile_plane", feature
10582     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10585     doc.ClearSelection2 True
10586     StartSketchOnFeature Ref("profile_plane")
10587     VerifyProfilePlane
10588     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10589     ProfileCentre p
10590     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10591     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10593     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10594     EndEntity
10595     Require segment, "Sketch entity creation failed"
10596     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10597     PierceCircle segment, Ref("curve")
10598     profileCircleRadius = 0.001#
10599     DiagCircleCentre segment
10600     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10602     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10604     doc.SketchManager.InsertSketch True
10605     Set feature = NewestFeature()
10606     Remember "profile", feature
10607     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10610     doc.ClearSelection2 True
10611     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10612     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10619     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10622     doc.ClearSelection2 True
10623     StartSketch "XZ", Nothing, 0.0#
10624     p = LocalPoint(0.0#, 0.0#, 0.0#)
10625     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10626     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10628     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10629     EndEntity
10630     Require segment, "Sketch entity creation failed"
10631     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10633     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10635     doc.SketchManager.InsertSketch True
10636     Set feature = NewestFeature()
10637     Remember "axis_circle", feature
10638     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10641     doc.ClearSelection2 True
10642     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10643     Remember "curve", feature
10644     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10647     doc.ClearSelection2 True
10648     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10649     Remember "profile_plane", feature
10650     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10653     doc.ClearSelection2 True
10654     StartSketchOnFeature Ref("profile_plane")
10655     VerifyProfilePlane
10656     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10657     ProfileCentre p
10658     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10659     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10661     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10662     EndEntity
10663     Require segment, "Sketch entity creation failed"
10664     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10665     PierceCircle segment, Ref("curve")
10666     profileCircleRadius = 0.001#
10667     DiagCircleCentre segment
10668     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10670     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10672     doc.SketchManager.InsertSketch True
10673     Set feature = NewestFeature()
10674     Remember "profile", feature
10675     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10678     doc.ClearSelection2 True
10679     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10680     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10687     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10690     doc.ClearSelection2 True
10691     StartSketch "XZ", Nothing, 0.0#
10692     p = LocalPoint(0.0#, 0.0#, 0.0#)
10693     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10694     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10696     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10697     EndEntity
10698     Require segment, "Sketch entity creation failed"
10699     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10701     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10703     doc.SketchManager.InsertSketch True
10704     Set feature = NewestFeature()
10705     Remember "axis_circle", feature
10706     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10709     doc.ClearSelection2 True
10710     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10711     Remember "curve", feature
10712     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10715     doc.ClearSelection2 True
10716     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10717     Remember "profile_plane", feature
10718     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10721     doc.ClearSelection2 True
10722     StartSketchOnFeature Ref("profile_plane")
10723     VerifyProfilePlane
10724     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10725     ProfileCentre p
10726     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10727     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10729     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10730     EndEntity
10731     Require segment, "Sketch entity creation failed"
10732     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10733     PierceCircle segment, Ref("curve")
10734     profileCircleRadius = 0.001#
10735     DiagCircleCentre segment
10736     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10738     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10740     doc.SketchManager.InsertSketch True
10741     Set feature = NewestFeature()
10742     Remember "profile", feature
10743     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10746     doc.ClearSelection2 True
10747     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10748     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10755     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10758     doc.ClearSelection2 True
10759     StartSketch "XZ", Nothing, 0.0#
10760     p = LocalPoint(0.0#, 0.0#, 0.0#)
10761     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10762     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10764     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10765     EndEntity
10766     Require segment, "Sketch entity creation failed"
10767     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10769     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10771     doc.SketchManager.InsertSketch True
10772     Set feature = NewestFeature()
10773     Remember "axis_circle", feature
10774     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10777     doc.ClearSelection2 True
10778     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10779     Remember "curve", feature
10780     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10783     doc.ClearSelection2 True
10784     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10785     Remember "profile_plane", feature
10786     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10789     doc.ClearSelection2 True
10790     StartSketchOnFeature Ref("profile_plane")
10791     VerifyProfilePlane
10792     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10793     ProfileCentre p
10794     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10795     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10797     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10798     EndEntity
10799     Require segment, "Sketch entity creation failed"
10800     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10801     PierceCircle segment, Ref("curve")
10802     profileCircleRadius = 0.001#
10803     DiagCircleCentre segment
10804     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10806     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10808     doc.SketchManager.InsertSketch True
10809     Set feature = NewestFeature()
10810     Remember "profile", feature
10811     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10814     doc.ClearSelection2 True
10815     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10816     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10823     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10826     doc.ClearSelection2 True
10827     StartSketch "XZ", Nothing, 0.0#
10828     p = LocalPoint(0.0#, 0.0#, 0.0#)
10829     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10830     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10832     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10833     EndEntity
10834     Require segment, "Sketch entity creation failed"
10835     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10837     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10839     doc.SketchManager.InsertSketch True
10840     Set feature = NewestFeature()
10841     Remember "axis_circle", feature
10842     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10845     doc.ClearSelection2 True
10846     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10847     Remember "curve", feature
10848     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10851     doc.ClearSelection2 True
10852     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10853     Remember "profile_plane", feature
10854     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10857     doc.ClearSelection2 True
10858     StartSketchOnFeature Ref("profile_plane")
10859     VerifyProfilePlane
10860     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10861     ProfileCentre p
10862     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10863     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10865     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10866     EndEntity
10867     Require segment, "Sketch entity creation failed"
10868     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10869     PierceCircle segment, Ref("curve")
10870     profileCircleRadius = 0.001#
10871     DiagCircleCentre segment
10872     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10874     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10876     doc.SketchManager.InsertSketch True
10877     Set feature = NewestFeature()
10878     Remember "profile", feature
10879     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10882     doc.ClearSelection2 True
10883     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10884     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10891     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10894     doc.ClearSelection2 True
10895     StartSketch "XZ", Nothing, 0.0#
10896     p = LocalPoint(0.0#, 0.0#, 0.0#)
10897     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10898     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10900     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10901     EndEntity
10902     Require segment, "Sketch entity creation failed"
10903     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10905     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10907     doc.SketchManager.InsertSketch True
10908     Set feature = NewestFeature()
10909     Remember "axis_circle", feature
10910     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10913     doc.ClearSelection2 True
10914     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10915     Remember "curve", feature
10916     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10919     doc.ClearSelection2 True
10920     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10921     Remember "profile_plane", feature
10922     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10925     doc.ClearSelection2 True
10926     StartSketchOnFeature Ref("profile_plane")
10927     VerifyProfilePlane
10928     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10929     ProfileCentre p
10930     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10931     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10933     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10934     EndEntity
10935     Require segment, "Sketch entity creation failed"
10936     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10937     PierceCircle segment, Ref("curve")
10938     profileCircleRadius = 0.001#
10939     DiagCircleCentre segment
10940     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
10942     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10944     doc.SketchManager.InsertSketch True
10945     Set feature = NewestFeature()
10946     Remember "profile", feature
10947     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10950     doc.ClearSelection2 True
10951     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
10952     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10959     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10962     doc.ClearSelection2 True
10963     StartSketch "XZ", Nothing, 0.0#
10964     p = LocalPoint(0.0#, 0.0#, 0.0#)
10965     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10966     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10968     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10969     EndEntity
10970     Require segment, "Sketch entity creation failed"
10971     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10973     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10975     doc.SketchManager.InsertSketch True
10976     Set feature = NewestFeature()
10977     Remember "axis_circle", feature
10978     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10979     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10981     doc.ClearSelection2 True
10982     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10983     Remember "curve", feature
10984     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10987     doc.ClearSelection2 True
10988     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10989     Remember "profile_plane", feature
10990     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10993     doc.ClearSelection2 True
10994     StartSketchOnFeature Ref("profile_plane")
10995     VerifyProfilePlane
10996     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10997     ProfileCentre p
10998     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10999     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11001     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11002     EndEntity
11003     Require segment, "Sketch entity creation failed"
11004     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11005     PierceCircle segment, Ref("curve")
11006     profileCircleRadius = 0.001#
11007     DiagCircleCentre segment
11008     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11010     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11012     doc.SketchManager.InsertSketch True
11013     Set feature = NewestFeature()
11014     Remember "profile", feature
11015     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11018     doc.ClearSelection2 True
11019     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11020     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
11027     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11030     doc.ClearSelection2 True
11031     StartSketch "XZ", Nothing, 0.0#
11032     p = LocalPoint(0.0#, 0.0#, 0.0#)
11033     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
11034     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11036     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
11037     EndEntity
11038     Require segment, "Sketch entity creation failed"
11039     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11043     doc.SketchManager.InsertSketch True
11044     Set feature = NewestFeature()
11045     Remember "axis_circle", feature
11046     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
11047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11049     doc.ClearSelection2 True
11050     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
11051     Remember "curve", feature
11052     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
11053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11055     doc.ClearSelection2 True
11056     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
11057     Remember "profile_plane", feature
11058     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
11059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11061     doc.ClearSelection2 True
11062     StartSketchOnFeature Ref("profile_plane")
11063     VerifyProfilePlane
11064     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
11065     ProfileCentre p
11066     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
11067     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
11069     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
11070     EndEntity
11071     Require segment, "Sketch entity creation failed"
11072     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
11073     PierceCircle segment, Ref("curve")
11074     profileCircleRadius = 0.001#
11075     DiagCircleCentre segment
11076     NoteProbe
    stepLabel = currentIdentity & ": ClearSelection2"
11078     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11080     doc.SketchManager.InsertSketch True
11081     Set feature = NewestFeature()
11082     Remember "profile", feature
11083     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
11084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11086     doc.ClearSelection2 True
11087     Set feature = SweepAlongHelix(Ref("profile"), Ref("curve"))
11088     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
11097     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
11098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11100     doc.ClearSelection2 True
11101     StartSketch "XZ", Nothing, 0.0#
11102     p = LocalPoint(0.0#, 0.0#, 0.0#)
11103     q = LocalPoint(0.04#, 0.0#, 0.0#)
11104     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11105     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11107     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11108     EndEntity
11109     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11111     segment.ConstructionGeometry = False
11112     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11113     p = LocalPoint(0.04#, 0.0#, 0.0#)
11114     q = LocalPoint(0.04#, 0.0#, 0.005#)
11115     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11116     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11118     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11119     EndEntity
11120     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11122     segment.ConstructionGeometry = False
11123     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11124     p = LocalPoint(0.04#, 0.0#, 0.005#)
11125     q = LocalPoint(0.005#, 0.0#, 0.005#)
11126     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11127     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11129     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11130     EndEntity
11131     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11133     segment.ConstructionGeometry = False
11134     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11135     p = LocalPoint(0.005#, 0.0#, 0.005#)
11136     q = LocalPoint(0.005#, 0.0#, 0.03#)
11137     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11138     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11140     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11141     EndEntity
11142     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11144     segment.ConstructionGeometry = False
11145     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11146     p = LocalPoint(0.005#, 0.0#, 0.03#)
11147     q = LocalPoint(0.0#, 0.0#, 0.03#)
11148     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11149     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11151     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11152     EndEntity
11153     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11155     segment.ConstructionGeometry = False
11156     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
11157     p = LocalPoint(0.0#, 0.0#, 0.03#)
11158     q = LocalPoint(0.0#, 0.0#, 0.0#)
11159     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
11160     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
11162     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
11163     EndEntity
11164     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
11166     segment.ConstructionGeometry = False
11167     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
11169     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
11171     doc.SketchManager.InsertSketch True
11172     Set feature = NewestFeature()
11173     Remember "0", feature
11174     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
11175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11177     doc.ClearSelection2 True
11178     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
11180     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
11182     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
11183     Remember "1", feature
11184     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
11185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11187     doc.ClearSelection2 True
11188     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
11189     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
11191     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
11192     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
11197     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
11198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
11200     doc.ClearSelection2 True
11201     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
11202     Set feature = doc
11203     Remember "0", feature
End Sub
